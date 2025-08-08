/* $Header: /ApplicationDB/Stored Procedures/PoReceivingTrxPostSp.sp 185   5/18/17 3:13p pgross $  */
/*
***************************************************************
*                                                             *
*                           NOTICE                            *
*                                                             *
*   THIS SOFTWARE IS THE PROPERTY OF AND CONTAINS             *
*   CONFIDENTIAL INFORMATION OF INFOR AND/OR ITS AFFILIATES   *
*   OR SUBSIDIARIES AND SHALL NOT BE DISCLOSED WITHOUT PRIOR  *
*   WRITTEN PERMISSION. LICENSED CUSTOMERS MAY COPY AND       *
*   ADAPT THIS SOFTWARE FOR THEIR OWN USE IN ACCORDANCE WITH  *
*   THE TERMS OF THEIR SOFTWARE LICENSE AGREEMENT.            *
*   ALL OTHER RIGHTS RESERVED.                                *
*                                                             *
*   (c) COPYRIGHT 2010 INFOR.  ALL RIGHTS RESERVED.           *
*   THE WORD AND DESIGN MARKS SET FORTH HEREIN ARE            *
*   TRADEMARKS AND/OR REGISTERED TRADEMARKS OF INFOR          *
*   AND/OR ITS AFFILIATES AND SUBSIDIARIES. ALL RIGHTS        *
*   RESERVED.  ALL OTHER TRADEMARKS LISTED HEREIN ARE         *
*   THE PROPERTY OF THEIR RESPECTIVE OWNERS.                  *
*                                                             *
***************************************************************
*/

/* $Archive: /ApplicationDB/Stored Procedures/PoReceivingTrxPostSp.sp $
 *
 * SL9.01 185 221560 pgross Thu May 18 15:13:27 2017
 * Landed costs are not handled correctly during Debit Returns. There is an imbalance Vouchers payable.
 * create negative lc_rcpt records
 *
 * SL9.01 184 228194 Hjia Mon May 08 04:15:50 2017
 * Code Review RS7472 - Issue 2
 * 228194:
 * During PO Receiving, restricion code of serial number not inserted correctly. Variable @SerialTrxRestrictCode is not set to null before selected from sertial table which causes a result of getting value from previous loop record.
 *
 * SL9.01 183 RS8137 Mmarsolo Mon Apr 17 14:47:53 2017
 * RS8137 - Alter I= messages if returning severity = 16.
 *
 * SL9.01 182 RS7472 qzhang3 Mon Apr 10 01:18:09 2017
 * RS7472 - Save trxrescode to serial table
 *
 * SL9.01 181 215046 Lqian2 Tue Mar 21 04:10:20 2017
 * Issue 215046, update ETP block.
 *
 * SL9.01 180 RS6098 qzhang3 Mon Mar 13 04:08:39 2017
 * RS6098 - Make sp parameter consistent
 *
 * SL9.01 179 RS6098 qzhang3 Tue Mar 07 05:57:17 2017
 * RS6098 - Update manufactured and exp date for preassigned serial number
 *
 * SL9.01 178 RS6098 qzhang3 Mon Mar 06 03:41:18 2017
 * RS6098 - Retrieve sn from tmp_ser to serial table
 *
 * SL9.01 177 RS7504 mreyes Mon Jan 30 02:22:46 2017
 * RS7504 : adjusted line spacing
 *
 * SL9.01 176 RS7504 mreyes Mon Jan 30 02:19:46 2017
 * RS7504 : adjusted line spacing
 *
 * SL9.01 175 RS7504 mreyes Thu Jan 26 01:57:05 2017
 * RS7504 : Added @PoItemRevision, @ItemRevisionTracked and @ItemLotTracked in declaration. Included @PoItemRevision in getting values from poitem table. Additional condition for checking of poline Item if LotTracked and RevisionTracked and setting PoItemRevision to NULL to be passed in LotAddSp.
 *
 * SL9.01 174 222561 calagappan Wed Dec 14 12:09:48 2016
 * Incorrect Lot, serial and reservations on customer order sourced from purchase order when order line receiving is split
 * Pass session IDs to existing SPs to update reservation number
 *
 * SL9.01 173 212919 Ehe Tue May 24 02:34:52 2016
 * Validate 'Accum PO Value' and 'Accum Received Value'
 * 212919 Change the logic to get the exchange between the vendor LCR currency code and PO currency code.
 *
 * SL9.01 172 212375 Lchen3 Wed May 18 21:54:05 2016
 * PO Line status not changing to Filled when partially receipt with GRN/s that are created separately
 * issue 212375
 *  if the rounded quantities are the same, allow the change of status to occur.  Rounding is based upon the Inventory Parameters.
 *
 * SL9.01 171 210791 Lchen3 Tue Apr 26 23:27:03 2016
 * Qty Shipped on GRN Lines is changed after PO Receiving.
 * issue 210791
 * don't update qty shipped for exists GRN Lines when PO receiving.
 *
 * SL9.01 170 RS6770 Lliu Mon Feb 22 01:58:56 2016
 * RS6770
 * Back the landed cost with default currency.
 *
 * SL9.01 169 RS6770 Lliu Tue Feb 16 02:15:43 2016
 * RS6770
 * Use PO Currency instead of Vendor Currency.
 *
 * SL9.01 168 RS6298 Lqian2 Wed Dec 23 04:47:15 2015
 * RS6298
 *
 * SL9.01 167 203485 Cliu Mon Dec 21 02:55:13 2015
 * Incorrect 'qty ready' returned on customer order line which is reserved and sourced from a purchase order whose material has been returned to the vendor.
 * Issue:203485
 * Update the quantity ready if there is not a reservation for the CO Line.
 *
 * SL9.01 166 RS7116 Jsun Mon Dec 14 05:02:14 2015
 * RS7116:
 * 1.) Added the variable @DocumentNum and modified the ETP block;
 * 2.) Modified the interface invoking the stored prcedure PoReceivingTrxVariancesSp;
 * 3.) Modified the INSERT INTO matltran() section to include the column document_num.
 *
 * SL9.01 165 204743 Cliu Fri Dec 04 01:03:14 2015
 * PO receiving, transfer ship and transfer receive are populating the serial record's trans_num field
 * Issue:204743
 * Remove the logic to update the transaction number in serial table.
 *
 * SL9.01 164 108769 pgross Fri Nov 13 14:33:16 2015
 * Landed costs are not handled correctly during Debit Returns.   There is an imbalance between GL and Vouchers payable report as a result
 * do not delete lc_rcpt records which have been vouchered
 *
 * SL9.01 163 194655 calagappan Thu Jul 30 13:26:33 2015
 * Vouchers Payable Report is wrong when there are receipts and negative reciepts with landed costs.
 * During returns when calculating average item unit costs, ignore vouchered landed costs
 *
 * SL9.01 162 196536 Ltaylor2 Wed Jul 29 08:32:09 2015
 * Quantity Shipped set to zero on Goods Receiving Notes Lines
 * Issue 196536 - Update grn_line.qty_shipped_conv
 *
 * SL9.01 161 197921 pgross Thu Jul 09 13:58:04 2015
 * The Vendor of PO Dist journal for landed cost is wrong when processing PO receiving by GRN
 * corrected parameter names
 *
 * SL9.01 160 197921 pgross Thu Jul 09 13:49:46 2015
 * The Vendor of PO Dist journal for landed cost is wrong when processing PO receiving by GRN
 * pass landed cost vendors down to ReceivingTrxLCSp
 *
 * SL9.01 159 194082 Sxu Fri Jun 26 03:50:40 2015
 * surcharge is added again with second partial receipt of line.
 * Issue 194082 - Modify Sp PoReceivingTrxPostSp, exclude Surcharge from the update to poitem costs.
 *
 * SL9.01 158 195514 pgross Thu May 28 16:03:51 2015
 * Performing a shipment against one order also unreserves the second serial and changes its reference to the other order.
 * include joining on item when also joining on ser_num
 *
 * SL9.01 157 194780 pgross Mon May 11 12:54:02 2015
 * Need better error message
 * minor correction to previous version
 *
 * SL9.01 156 194780 pgross Mon May 11 10:25:19 2015
 * do not ignore error messages coming from CurrCnvtSp
 *
 * SL9.00 155 184408 Djackson Tue Sep 23 13:37:03 2014
 * Additional Coding for RS5618 Part 3
 * 184408 - WM
 *
 * SL9.00 154 181158 Lqian2 Thu Jul 31 03:43:43 2014
 * Your session has been deleted. You must close your session and log on again to continue.
 * Issue 181158, Call dbo.InitSessionContextWithUserSp instead of dbo.InitSessionSp.
 *
 * SL9.00 153 179476 Sxu Wed Jul 16 05:55:50 2014
 * Unable to Receive Lot & SN Tracked Item
 * Issue 179476 - modify SP PoReceivingTrxPostSp to add an input parameter @CallFrom, only if it is 'POReceivingListProcessSp', then it will initial the session id and also clear this session id.
 *
 * SL9.00 152 178746 Cajones Fri May 02 10:16:23 2014
 * Purchase Order Receipts updated with wrong user
 * Issue 178746
 * -Added new input parameter - UserID
 * -Added logic to use the new UserID parameter to lookup the UserName.  Also added logic to create a Connectioninformation record containing the UserName which is used later to populate the CreatedBy/UpdatedBy fields on the po_rcpt table.
 *
 * SL9.00 151 177544 pgross Fri Apr 25 10:15:29 2014
 * The Currency of PO Disc journal for landed cost is wrong when processing PO return by GRN
 * relocated assignment of landed cost currency codes
 *
 * SL9.00 150 177986 pgross Thu Apr 10 16:48:59 2014
 * When processing a negative purchase order return the EU SSD return transaction has a negative SSD and foreign value when it should be positive
 * adjust the sign for returns
 *
 * SL9.00 149 176034 Cliu Wed Apr 09 23:34:54 2014
 * Return shows negative cost
 * Issue:176034
 * Change the method which calculated the average material cost of the non-inventory item from the matltran and matltran_amt table to only consider what was already received and returned.
 *
 * SL9.00 148 176034 Cliu Tue Apr 08 05:57:05 2014
 * Return shows negative cost
 * Issue:176034
 * Change to not consider what was already vouchered and adjusted to calculate the unit cost in po_vch table.
 *
 * SL9.00 147 177641 pgross Wed Apr 02 16:07:33 2014
 * The item unit weight when amended on the purchase order line reverts back to the item master default when carrying out purchase order receiving
 * do not reset the poitem unit weight
 *
 * SL9.00 146 177730 pgross Wed Apr 02 10:38:14 2014
 * When processing a purchase order return (either negative or DR return) the EU SSD return transaction does not populate the Suppl Units field correctly.
 * populate suppl_qty on returns
 *
 * SL9.00 145 177483 pgross Fri Mar 28 08:46:45 2014
 * Non-Inventory Purchase Order journals post correct domestic values but foreign debits posted as credits.
 * do not flip the sign on the foreign non-inventory journal amount
 *
 * SL9.00 144 175522 Cliu Tue Mar 04 04:44:56 2014
 * Non-inventory item without description with positive and negative receipts has incorrect amounts after price changed
 * Issue:175522
 * Use ISNULL function to compare the matltran.item with @Item.
 *
 * SL9.00 143 173400 pgross Thu Dec 26 13:38:48 2013
 * Cannot execute PO Receiving when use the existing Lot Number
 * only check for Lot permission when the lot does not exist
 *
 * SL9.00 142 169051 pgross Tue Dec 10 14:06:20 2013
 * only update qty_ready when line status if P, O, F
 *
 * SL9.00 141 169194 calagappan Tue Nov 05 15:49:46 2013
 * PO Receiving - when entering the new lot, system does not show the authorization message for Lot correctly.
 * Pass in correct lot authorization message parameters
 *
 * SL8.04 140 168824 Lqian2 Mon Sep 16 03:37:42 2013
 * When Receiving Using an Existing Container - the grid qnty does NOT update
 * Issue 168824, container_item.qty_contained when the container_num and item already exists.
 *
 * SL8.04 139 162207 pgross Tue May 14 14:47:49 2013
 * Foreign amount does not equal domestic amount in Journal Entries
 * changed the foreign amount on the non-inventory account transaction to include landed costs
 *
 * SL8.04 138 158743 calagappan Tue Apr 09 13:52:16 2013
 * incorrect journal entries when currency conversion and purchase overhead
 * Use domestic material costs to calculate domestic purchase overhead amounts
 *
 * SL8.04 137 157619 Cliu Wed Jan 30 04:41:52 2013
 * reversing transaction in po receiving leaves in preassigned status
 * Issue:157619
 * Use the @SerialRefRelease to check whether the po is blanket or not instead of using @PoType.
 *
 * SL8.04 136 157619 Cliu Wed Jan 30 03:52:28 2013
 * reversing transaction in po receiving leaves in preassigned status
 * Issue:157619
 * If the serial number which reversed from purchase order receiving is new generated when did a receipt for a preassign serial-tracked item, it should change the status to ?N?(Not Used Or Posted).
 *
 * SL8.04 135 156514 Bli2 Thu Jan 17 02:33:37 2013
 * Cannot Preassign the same lot number to two jobs for the same item with Generate Unique Lot unchecked.
 * Issue 156514 - Using ref columns when updating preassigned_lot.
 *
 * SL8.04 134 RS3377 Dlai Tue Jan 15 02:43:38 2013
 * RS337 Change back from UMConvFactor2Type to UMConvFactorType
 *
 * SL8.04 133 RS5855 Bbai Tue Jan 15 02:18:52 2013
 * RS5855:
 * Add an input paramter Vend Invoice Num and insert it into po_rcpt.
 *
 * SL8.04 132 154851 calagappan Fri Nov 09 15:53:12 2012
 * Voucher Payable not matching with Journal entries when   PO negative receiving
 * Exclude vouchered amounts when calculating average unit cost to store in po_vch table
 *
 * SL8.04 131 135457 Bbai Thu Aug 16 02:35:00 2012
 * A message pops up when trying displaying a record has a large quantity over 10 digits to the left of the decimal with negative sign.
 * Issue 135457:
 * Change QtyPerType to QtyUnitType.
 *
 * SL8.04 130 148648 Djackson Tue Jun 12 15:13:55 2012
 * Purchase Order Line is not being set to Filled when received quantity is within lower PO Tolerance limit.
 * 148648 - Non Inventory Item Lower tolerance set to null if the item does not exist
 *
 * SL8.03 129 146452 Ddeng Mon Jun 04 00:27:07 2012
 * Issue fro RS 5397 implementation of PO-CO Automation
 * Issue 146452: Rollback to version 126.
 *
 * SL8.03 127 147434 calagappan Thu Apr 12 14:11:47 2012
 * negative receipt on non-inventory item show incorrect dollar amts on report
 * When returning a non-inventory item treat it as actual/average cost item and use average unit material cost
 *
 * SL8.03 126 134983 pgross Wed Jan 25 14:06:00 2012
 * replaced UMConvFactorType with UMConvFactor2Type
 *
 * SL8.03 125 145009 pgross Tue Nov 22 10:30:09 2011
 * Wrong unit cost created for new lot when perform PO Return for the specific cost item
 * create lot_loc record with domestic cost
 *
 * SL8.03 124 143446 DPalmer Wed Oct 12 09:23:31 2011
 * Negative PO Receiving using a Preassigned SN item not working
 * Issue 143446 - If doing a negative receipt for a serial-tracked item, change the Serial status to "P" (preassigned) instead of "N".
 *
 * SL8.03 123 143322 jray Thu Sep 29 11:34:13 2011
 * Preassign serial status is not updating on receipt
 * Issue 143324: Removed logic that set status to 'P' if Preassigned Serials was being used.  When Preassigned Serials are used, upon positive receipt of serial-tracked qty, the logic should continue to set the status to I "In Inventory".
 *
 * SL8.03 122 142266 Ddeng Fri Sep 23 04:38:32 2011
 * Receive into container when the inventory balance is negative
 * Issue 142266
 * Prevent Receiving into container when inventory balance is negative.
 *
 * SL8.03 121 142012 pgross Wed Sep 07 14:25:03 2011
 * Domestic Estimated Amount is not correct on Generate Landed Cost Vouchers
 * adjusted when landed costs are rounded
 *
 * SL8.03 120 140357 DPalmer Thu Sep 01 16:33:19 2011
 * Error when receiving serial number into container
 * Issue 140357 - If a serial record is found with status 'P', then it is OK to use.
 *
 * SL8.03 119 139920 calagappan Mon Jul 11 18:03:48 2011
 * The SSD Value on the EU SSD form is incorrect after running Purchase Order Receiving
 * In SSD table, export_value in domestic currency and foreign_value in vendor?s currency
 * should be extended receipt cost
 *
 * SL8.03 118 139153 DPalmer Fri Jun 24 16:01:23 2011
 * Preassigned Lots are not being used during receiving
 * Issue 139153
 *    Get Preassign_Lots / Serials from poitem instead of item.
 *    Update preassigned_lot.qty_received correctly.
 *    Corrected other incorrect updates made in revision 114.
 *
 * SL8.03 117 rs4892 Jpan2 Wed May 25 22:38:39 2011
 * RS4892 Add Container Number as a part of parameters.
 *
 * SL8.03 116 RS4581 Ezi Wed May 11 02:17:59 2011
 * RS4581 - Add Mfg Part Number (AML - AVL)
 *
 * SL8.03 115 rs4800 Jpan2 Thu Mar 24 02:16:04 2011
 * RS4800 correct value of @PurchOvhdCost when cost type is "A"
 *
 * SL8.03 114 rs4854 Dahn Wed Mar 23 10:11:45 2011
 * RS4854. Modify the script so it updates preassigned lots and preassign serials.
 *
 * SL8.03 113 rs4800 Jpan2 Wed Mar 23 04:30:24 2011
 * RS4800 remove div 100.
 *
 * SL8.03 112 rs4800 Jpan2 Wed Mar 23 01:16:23 2011
 * RS4800 - include Purchase Overhead, revise the values of the matltran, matltran_amt, journal (PO Dist).
 *
 * SL8.03 111 RS3384 Ezi Wed Feb 23 21:11:55 2011
 * RS3384 - Transaction User Initials
 *
 * SL8.03 110 136277 pgross Tue Feb 15 16:29:17 2011
 * Planned costs are being updated to Received cost upon Purchase Order Receiving - Job Issue for non-item master job materials
 * do not update jobmatl costs
 *
 * SL8.03 109 rs4854 Kbotley Fri Feb 04 16:27:50 2011
 * RS4854 - Addition of Item to the select on the serial table
 *
 * SL8.03 108 134489 pgross Thu Dec 16 15:55:15 2010
 * Wrong Rejected Qty updated to GRN Line when perform DR Return
 * update grn_line.qty_rej in the same way as poitem.qty_rejected
 *
 * SL8.03 107 132627 flagatta Wed Sep 01 14:37:45 2010
 * Make VAT enhancements per RS4916
 * Do not create ssd if Process Indicator = 3. (RS4916)  132627
 *
 * SL8.03 106 131025 calagappan Fri Jul 23 11:08:09 2010
 * Journal Entries missing control numbers.
 * Include control numbers when non-inventoried item received at zero cost is returned at a different cost.
 *
 * SL8.03 105 129752 pgross Fri Jul 02 11:12:18 2010
 * UM is blank when creating GRN during PO receiving for reject qty
 * assign U/M when the grn_line record is created
 *
 * SL8.02 104 130147 pgross Wed May 26 12:51:14 2010
 * reservation problems when receive serial tracked item xref to customer order
 * 1)  set serial status to 'I' when a new reservation cannot be created
 * 2)  properly assign reservation number to serial records
 *
 * SL8.02 103 127470 calagappan Mon May 17 14:12:35 2010
 * Running the EU Supplementary Statistical Declaration (SSD) Report for a transaction where the commodity code does not require Suppl Units to be calculated, the report will display a value when it should display a 0.
 * Calculate EU SSD?s Suppl Unit value only when Commodity Code Suppl Units Required flag is on
 *
 * SL8.02 102 128675 Mewing Tue Apr 27 14:44:24 2010
 * Update Copyright to 2010
 *
 * SL8.02 101 128550 calagappan Thu Apr 08 17:18:36 2010
 * Vouchers Payable and GL out of balance after negative receipt on item with uom conversion
 * During returns use unrounded average unit cost to store in po_vch table
 *
 * SL8.02 100 rs4494 Vlitmano Wed Mar 31 14:38:38 2010
 * RS4494 - added some logic to pull the costing information from itemwhse table in a case when item costing is done at a whse level.
 *
 * SL8.02 99 128634 pgross Mon Mar 29 14:05:04 2010
 * Invoice Number not clearing when bringing a serial number back into inventory
 * initialize non-PO columns to default values when reusing a serial number
 *
 * SL8.02 98 127238 calagappan Tue Mar 16 12:07:12 2010
 * Voucher Payable Report is wrong after the invoice, debit then invoice.
 * During debit returns calculate average exchange stored in po_vch table based on material cost.
 *
 * SL8.02 97 rs4588 Dahn Thu Mar 04 15:20:58 2010
 * rs4588 copyright header changes
 *
 * SL8.02 96 124511 pgross Thu Oct 01 15:27:08 2009
 * Incorrect Exchange Rate on Generate Landed Cost Vouchers with fixed exchange rate
 * only use the fixed exchange rate when the vendor currency matches the landed cost currency
 *
 * SL8.01 95 123915 calagappan Wed Sep 16 15:25:39 2009
 * Vouchers Payable Report does not balance to GL when there is a Debit Return on receipt where there was a PIV entry
 * During debit returns calculate average unit cost based on vouchered amounts.
 *
 * SL8.01 94 123171 calagappan Mon Sep 14 13:19:20 2009
 * Incorrect journal entry when receiving foreign currency PO.
 * Do not round intermediate calculated domestic unit cost.
 *
 * SL8.01 93 123694 pgross Tue Sep 01 14:21:45 2009
 * Quantity Move -  moving lifo\fifo lot tracked item creates incorrect lifo\fifo stack.
 * assign the correct costs to the new lot_loc record
 *
 * SL8.01 92 123345 calagappan Wed Aug 26 11:22:50 2009
 * Vouchers Payable Report can be Out Of Balance with G/L after a return with a currency rate change.
 * During negative receipts calculate average exchange rate to store in po_vch table.
 *
 * SL8.01 91 121497 calagappan Tue Jun 23 17:33:45 2009
 * Entering the negative PO receiving cannot removed the received records from Generate Landed Cost voucher
 * During negative return update or delete all lc_rcpt rows associated with a po_rcpt.
 * Use transaction date to obtain landed costs exchange rate.
 *
 * SL8.01 90 121790 pgross Wed Jun 17 15:27:30 2009
 * do not multiply the Export Value by the quantity
 *
 * SL8.01 89 121494 pgross Fri Jun 05 08:08:20 2009
 * Wrong Journal trans when use the same date of PO Receiving and Generate Landed Cost Vouchers
 * use the latest exchange rate for Landed Costs
 *
 * SL8.01 88 118690 pgross Mon Mar 30 11:03:59 2009
 * Serial tracked item received on a linked purchase order is not available to combined transfer order ship and receive
 * only reserve items when the cross-reference is to a CO
 *
 * SL8.01 87 RS4091 bbopp Thu Nov 20 15:17:31 2008
 * RS4091
 * Removed code associated with old EAM interface to the ESB.
 *
 * SL8.01 86 114247 pgross Wed Oct 15 09:46:00 2008
 * Estimate Demestic Amount incorrect after PO Negative Receiving ( Landed cost )
 * handle foreign currency Landed Cost vendor
 *
 * SL8.01 85 114247 pgross Tue Oct 14 15:04:16 2008
 * Estimate Demestic Amount incorrect after PO Negative Receiving ( Landed cost )
 * update rcvd_amt when updating lc_rcpt.qty_received
 *
 * SL8.01 84 rs3953 Vlitmano Tue Aug 26 17:09:52 2008
 * RS3953 - Changed a Copyright header?
 *
 * SL8.01 83 109371 calagappan Mon Aug 18 16:54:50 2008
 * The General Ledger and Vouchers Payable Report are out of balance after a series of receipts and negative receipts at different values
 * 1. Include returns when calculating average item cost
 * 2. Under specific conditions post variances to be included in vouchers payable report
 *
 * SL8.01 82 rs3953 Vlitmano Mon Aug 18 15:31:41 2008
 * Changed a Copyright header information(RS3959)
 *
 * SL8.01 81 109012 rbathula Sat May 24 05:34:06 2008
 * Foreign amount in PO Dist Journal for PO receipt is incorrect
 * Solving Issue:109012
 * For_Amount is rounded
 *
 * SL8.01 80 109190 pgross Thu May 22 11:01:29 2008
 *  Unit Cost on Material transaction report is different from the cost on form of Item lot Locations
 * added rounding of costs
 *
 * SL8.01 79 108360 ssalahud Tue Apr 22 09:11:03 2008
 * PO receiving transaction create serial number with status "Reserved or Hard Allocated" which cannot be shipped
 * Issue 108360
 * Serial status will be 'In Inventory' if the references given in the polines are not valid.
 *
 * SL8.01 78 107672 rbathula Thu Apr 17 06:21:15 2008
 * Negative PO receipts with Landed Costs are creating an imbalance between the General Ledger and Vouchers Payable Report
 * Solving Issue: 107672
 * Reverted back the changes done for issue 95973
 *
 * SL8.01 77 107536 pgross Mon Apr 07 17:16:30 2008
 * The voucher payable amount in "voucher Payable Report" not matching with that one in Journal Entries.
 * altered voucher cost calculation for returns
 *
 * SL8.01 76 108450 rbathula Mon Mar 24 02:37:36 2008
 * Cannot perform negative receipt for SN tracked items: "Serial Number that has [S/N: 99] and [Status: In Inventory] exists." and "0 Pending PO Receiving Transaction(s) were posted."
 * Solving Issue: 108450
 * validations prior to inserting/update serial table is done only when Receiveqty is greater than 0 as in poreceivingloopsp.
 *
 * SL8.01 75 105690 nmannam Fri Mar 14 00:38:50 2008
 * Same Serial number will be allocated to different item in Serial track table.
 * 105690-Included validations prior to inserting/update serial table as in poreceivingloopsp.
 *
 * SL8.01 74 107845 pgross Thu Feb 07 09:28:54 2008
 * Quantity Ordered field in Item Master is not updated correctly when PO DR return is processed
 * avoid updates to itemwhse which do not change qty_ordered
 *
 * SL8.00 73 106749 pgross Fri Nov 16 15:38:57 2007
 * Purchase Order Receiving is not creating Serial Records for all receiving transactions randomly
 * return an error when the serial count is incorrect
 *
 * SL8.00 72 105716 akottapp Wed Sep 26 00:59:01 2007
 * 2nd PO Line not updated on GoodsReceivingNotes form
 * Issue 105716 :
 * Check there exist a same grn_num, vend_num combination in grn_hdr table before inserting a row to grn_hdr table.
 *
 * SL8.00 71 105343 pgross Fri Sep 07 16:42:11 2007
 * Error Message does not exist:  Object:CK_po_vch_exch_rate, Type: 17
 * avoid setting exchange rate to zero when the line cost is zero on returns
 *
 * SL8.00 70 RS3681 magler Mon Jul 09 16:43:56 2007
 * Fixed qty conversion for tmp_export_po_rcpt
 *
 * SL8.00 69 RS3682 magler Mon Jul 02 14:20:01 2007
 * Moved bus task submittion to CheckForActiveBGTaskSp
 *
 * SL8.00 68 RS3681 magler Fri Jun 29 17:31:23 2007
 * Removed SupplyWeb interface points
 *
 * SL8.00 67 100724 pgross Thu May 17 14:20:43 2007
 * The Vouchers Payable report is not in sync with GL if a return is done after multiple receipts at different costs
 * corrected foreign currency calculation of return cost
 *
 * SL8.00 66 100724 pgross Wed May 16 12:02:30 2007
 * The Vouchers Payable report is not in sync with GL if a return is done after multiple receipts at different costs
 * added code to calcuate an average cost for a return
 *
 * SL8.00 65 101297 Hcl-ajain Wed May 09 06:47:32 2007
 * Issue # 101297
 * Added Handling of IncludeTaxInCost flag for PO's.
 *
 * SL8.00 64 99443 pgross Mon Feb 26 14:31:39 2007
 * DR Receipts of Serial Tracked Items in PO Receiving does not set serial No. Status correctly
 * backed out the fix for Issue 87971
 *
 * SL8.00 63 99443 pgross Mon Feb 26 14:16:42 2007
 * DR Receipts of Serial Tracked Items in PO Receiving does not set serial No. Status correctly
 * flip the sign on the quantity for returns prior to processing serial numbers
 *
 * SL8.00 62 RS2968 nkaleel Fri Feb 23 04:23:20 2007
 * changing copyright information(RS2968)
 *
 * SL8.00 61 98802 hcl-tiwasun Thu Feb 01 23:47:42 2007
 * Transaction detail on non inventory po receipt it not correct
 * Issue# 98802
 * Correct the Transaction detail on Non Inventory PO Receipt.
 *
 * SL8.00 60 98109 pgross Wed Jan 24 16:02:35 2007
 * Purchase Order Receiving - negative receipt to reverse a receipt with no GRN number.
 * when @GrnNum is NULL, first try to match a NULL po_rcpt.grn_num
 *
 * SL8.00 59 97346 Clarsco Mon Oct 23 11:23:15 2006
 * Application Lock failurer fails to stop process
 * Fixed Bug 97346
 * Added @Severity Trap following NextControlNumberSp call.
 *
 * SL8.00 58 97174 pgross Thu Oct 05 13:11:32 2006
 * Receipt Adjustments are throwing the total on Vouchers Payable Report out of balance with the General Ledger
 * for returns, create po_vch records using the original cost
 *
 * SL8.00 57 96072 DPalmer Tue Sep 19 13:53:50 2006
 * Improper use of lc_rcpt.curr_code and po.curr_code
 * lc_rcpt.curr_code is no longer updated on record insert.
 *
 * SL8.00 56 95972 pcoate Wed Aug 23 12:44:15 2006
 * Materials payable on the Vouchers Payable report does not match the balance in the Vouchers Payable journal.
 * Issue 95972 - The exch rate of po_vch debit return records will now be populated with the average exch rate of the assoicated po_vch voucher records.
 *
 * SL8.00 55 95973 pcoate Wed Aug 23 11:26:45 2006
 * Landed costs are not handled correctly during Debit Returns.   There is an imbalance between GL and Vouchers payable report as a result
 * Issue 95973 - lc_rcpt will no longer be updated during a debit return.  LC Inv Adj account will now be impacted.
 *
 * SL8.00 54 92432 kishore.kvrk Tue Aug 22 07:42:12 2006
 * Currency conversion failures have no message.
 * Issue No : 92432, Added "@Severity" check for calls to CurrCnvtSp
 *
 * SL8.00 53 95514 pcoate Thu Jul 27 16:50:12 2006
 * Landed cost for Actual costed items is being received at the wrong cost.
 * Issue 95514 - Set lc_rcpt.rcvd_amt to the foriegn currency received amount in all cases.
 *
 * SL8.00 52 RS2968 prahaladarao.hs Tue Jul 11 10:37:57 2006
 * RS 2968, Name change CopyRight Update.
 *
 * SL8.00 51 92994 pcoate Wed Mar 22 14:12:24 2006
 * Generate Landed Cost Vouchers is picking up current exchange rate instead of Fixed Rate flagged on Purchase Order
 * Issue 92994 - Corrected landed cost currency exchange rates used for fixed rate POs.
 *
 * SL8.00 50 92817 pcoate Mon Mar 13 11:26:46 2006
 * PO receipt of serial tracked item sets all serial records to 'reserved or hard allocated'
 * Issue 92817 - Set serial status to'reserved or hard allocated' only when the poitem is cross referenced to something.
 *
 * SL8.00 49 91967 hcl-kumanav Wed Feb 08 23:36:57 2006
 * PO receiving adjustment SSD values incorrect
 * Issue# 91967
 * Modify the intialization fo variable @TExportValue with proper sign on the basis of negative receipt and transaction indicator
 *
 * SL8.00 48 90206 NThurn Mon Jan 30 06:30:03 2006
 * Do not use SCOPE_IDENTITY() with INSTEAD OF INSERT triggers.  (RS3158)
 *
 * SL8.00 47 91674 hcl-kumanav Thu Jan 12 00:19:45 2006
 * Reservations of Serial tracked item cross referenced to a PO from CO
 * Issue 91674
 * Added two new Variables @SerialRef_Num and @ItmReservable
 * Modifiy the insert into serial statement
 * Added new Update Statement for serial table updation for reservation number against particular Po Reference
 *
 * SL8.00 46 91818 NThurn Mon Jan 09 10:32:32 2006
 * Inserted standard External Touch Point call.  (RS3177)
 *
 * SL7.05 45 91137 Hcl-guptman Thu Dec 29 04:32:50 2005
 * Add WITH (READUNCOMMITTED) to item selects
 * Issue# 91137
 * Added WITH (READUNCOMMITTED) to item select that starts on Ln 3887(second one).
 *
 * SL7.05 44 90600 Hcl-mehtviv Fri Dec 16 01:38:46 2005
 * PO Dist journal transaction has null control number
 * Issue 90600.
 *
 * SL7.05 43 91123 hcl-singnee Fri Dec 16 01:26:08 2005
 * 0129 dbo.ExpandKy() shouldn't be used directly
 * Issue# 91123
 * Now dbo.ExpandKy() function is called only through other ExpandKy* functions.
 *
 * SL7.05 42 90222 Hcl-kavimah Fri Oct 28 02:03:59 2005
 * Purchase Order Receiving - error "you do not have add authorization [] "
 * Issue 90222,
 * added code for checking "Add Lot Authorization"
 *
 * SL7.05 41 88820 Grosphi Mon Aug 22 15:44:59 2005
 * Control number show as Blank when PO receiving and entered only Freight amount.
 * generate a Control Number when landed cost is non-zero
 *
 * SL7.05 40 87971 hcl-kansanu Thu Jul 21 07:03:31 2005
 * When doing Neg Debit Return, should query SN with Status of O
 * Issue # 87971
 *
 *
 *
 * SL7.05 39 87374 hcl-amargt Tue May 24 05:24:42 2005
 * Operator incorrect in design
 * Issue : 87374
 *
 * Operator corrected.The Under tolerance code is moved to new section.
 *
 * SL7.05 38 87053 hcl-kansanu Wed May 18 03:02:53 2005
 * Debit return doubling Order Quantity in Item record
 * Issue No. 87053
 *
 * Delete Statement regarding update ItemWhse Table.
 *
 * SL7.05 37 PRJ2385 hcl-amargt Fri May 13 04:06:42 2005
 * PRJ2385
 *
 * Included UnderTolerance verification when PoUnderTolerance of Item is not null or 0.
 *
 * SL7.05 36 86845 Coatper Tue Apr 12 16:51:22 2005
 * EC SSD value is being multipled by currency exchange rate - should be divided.
 * Issue 86845 - Changed the @FromDomestic parameter value passed to CurrCnvtSingleValueSp from 0 to 1.
 *
 * SL7.05 35 86625 Debmcw Thu Mar 24 14:38:55 2005
 * Cannot receive to location with negative on hand if inventory parameters flag "on hand negative" is not checked.
 * 86625
 *
 * SL7.04 35 86625 Debmcw Thu Mar 24 14:23:19 2005
 * Cannot receive to location with negative on hand if inventory parameters flag "on hand negative" is not checked.
 * 86625
 *
 * SL7.04 34 86066 Debmcw Tue Feb 22 11:41:42 2005
 * Negative receipt changes line status to Ordered
 * 86066
 *
 * $NoKeywords: $
 */
CREATE PROCEDURE dbo.extgen_PoReceivingTrxPostSp (
  @TransDate           DateType
, @Whse                WhseType
, @PoNum               PoNumType
, @PoLine              PoLineType
, @PoRelease           PoReleaseType
, @QtyToReceive        QtyUnitType
, @QtyToReject         QtyUnitType
, @Tran1UM             UMType               = NULL
, @Return              ListYesNoType
, @EcCode              EcCodeType           = NULL
, @HaveItem            ListYesNoType
, @Item                ItemType
, @Loc                 LocType
, @Lot                 LotType              = NULL
, @ReasonCode          ReasonCodeType       = NULL
, @Cost                CostPrcType
, @Material            CostPrcType
, @Duty                CostPrcType
, @Freight             CostPrcType
, @Brokerage           CostPrcType
, @Insurance           CostPrcType
, @LocFrt              CostPrcType
, @TranCost            CostPrcType          = NULL
, @TranMaterial        CostPrcType          = NULL
, @TranDuty            CostPrcType          = NULL
, @TranFreight         CostPrcType          = NULL
, @TranBrokerage       CostPrcType          = NULL
, @TranInsurance       CostPrcType          = NULL
, @TranLocFrt          CostPrcType          = NULL
, @FreightExchRate     ExchRateType         = 1
, @DutyExchRate        ExchRateType         = 1
, @BrokerageExchRate   ExchRateType         = 1
, @InsuranceExchRate   ExchRateType         = 1
, @LocFrtExchRate      ExchRateType         = 1
, @Consign             ListYesNoType
, @PackNum             GrnPackNumType       =  0
, @WorkKey             RefStrType           =  NULL
, @GRNExists           ListYesNoType        =  0      OUTPUT
, @GrnNum              GrnNumType           =  NULL
, @GrnLine             GrnLineType          =  0      OUTPUT
, @Infobar             InfobarType                    OUTPUT
, @ImportDocId         ImportDocIdType      = NULL
, @TaxAmount           AmountType           = NULL
, @TaxAmountConv       AmountType           = NULL
, @EmpNum              EmpNumType           = NULL
, @ManufacturerId      ManufacturerIdType   = NULL
, @ManufacturerItem    ManufacturerItemType = NULL
, @ContainerNum        ContainerNumType     = NULL
, @VendInvNum          TH_VendInvNumType    = NULL
, @UserID              TokenType            = NULL
, @CallFrom            NVARCHAR(100)        = NULL
, @DocumentNum         DocumentNumType      = NULL
)
AS

-- Begin of CallALTETPs.exe generated code.
-- Check for existence of alternate definitions (this section was generated and inserted by CallALTETPs.exe):
IF EXISTS (SELECT 1 FROM [optional_module] [om] WHERE ISNULL([om].[is_enabled],0) = 1
AND OBJECT_ID(QUOTENAME(OBJECT_NAME(@@PROCID) + CHAR(95) + [om].[ModuleName])) IS NOT NULL)
BEGIN
   DECLARE @ALTGEN TABLE ([SpName] SYSNAME)
   DECLARE @ALTGEN_SpName SYSNAME
   DECLARE @ALTGEN_Severity int

   INSERT INTO @ALTGEN ([SpName])
   SELECT QUOTENAME(OBJECT_NAME(@@PROCID) + CHAR(95) + [om].[ModuleName])
   FROM [optional_module] [om]
   WHERE ISNULL([om].[is_enabled], 0) = 1 AND
   OBJECT_ID(QUOTENAME(OBJECT_NAME(@@PROCID) + CHAR(95) + [om].[ModuleName])) IS NOT NULL

   WHILE EXISTS (SELECT 1 FROM @ALTGEN)
   BEGIN
      SELECT TOP 1 @ALTGEN_SpName = [SpName]
      FROM @ALTGEN

      -- Invoke the ALT routine, passing in (and out) this routine's parameters:
      EXEC @ALTGEN_Severity = @ALTGEN_SpName
           @TransDate
         , @Whse
         , @PoNum
         , @PoLine
      , @PoRelease
         , @QtyToReceive
         , @QtyToReject
         , @Tran1UM
         , @Return
         , @EcCode
         , @HaveItem
         , @Item
         , @Loc
         , @Lot
         , @ReasonCode
         , @Cost
         , @Material
         , @Duty
         , @Freight
         , @Brokerage
         , @Insurance
         , @LocFrt
         , @TranCost
         , @TranMaterial
         , @TranDuty
         , @TranFreight
         , @TranBrokerage
         , @TranInsurance
         , @TranLocFrt
         , @FreightExchRate
         , @DutyExchRate
         , @BrokerageExchRate
         , @InsuranceExchRate
         , @LocFrtExchRate
         , @Consign
         , @PackNum
         , @WorkKey
         , @GRNExists   OUTPUT
         , @GrnNum
         , @GrnLine   OUTPUT
         , @Infobar   OUTPUT
         , @ImportDocId
         , @TaxAmount
         , @TaxAmountConv
         , @EmpNum
         , @ManufacturerId
         , @ManufacturerItem
         , @ContainerNum
         , @VendInvNum
         , @UserID
         , @CallFrom
         , @DocumentNum

      -- ALTGEN routine can RETURN 1 to signal that the remainder of this standard routine should now proceed:
      IF @ALTGEN_Severity <> 1
         RETURN @ALTGEN_Severity

      DELETE @ALTGEN WHERE [SpName] = @ALTGEN_SpName
   END
END
-- End of alternate definitions code.


-- End of CallALTETPs.exe generated code.

IF @Return IS NULL
  SET @Return = 0

SET @TaxAmount = ISNULL(@TaxAmount,0)
SET @TaxAmountConv = ISNULL(@TaxAmountConv,0)

DECLARE
  @Severity      INT
, @MsgSeverity   INT
, @MsgParm1      InfobarType
, @SessionID     RowPointerType
, @Surcharge     CostPrcType
, @ItemContent   ListYesNoType
, @SkipCalQtyOrdered ListYesNoType
, @DomSurcharge      CostPrcType
, @TranDateRecordFind ListYesNoType
, @FeatureRS7786_4aActive    ListYesNoType

SET @Severity = 0
SET @SessionID = dbo.SessionIDSp()

DECLARE
  @UserCode   UserCodeType
, @UserName   LongListType
, @ID         UniqueIdentifier

--CSIB_97762 FM Start
DECLARE
    @ProductNameCSIB_97762      ProductNameType
   ,@FeatureIDCSIB_97762        ApplicationFeatureIDType
   ,@FeatureCSIB_97762Active    ListYesNoType
   ,@MexicanCountryPackOn   ListYesNoType

SET @ProductNameCSIB_97762 = 'CSI'
SET @FeatureIDCSIB_97762 = 'CSIB_97762'

EXEC @Severity      = dbo.IsFeatureActiveSp
     @ProductName   = @ProductNameCSIB_97762
   , @FeatureID     = @FeatureIDCSIB_97762
   , @FeatureActive = @FeatureCSIB_97762Active OUTPUT
   , @Infobar       = @Infobar OUTPUT

IF @Severity <> 0
   RETURN @Severity

EXEC @Severity      = dbo.IsFeatureActiveSp
     @ProductName   = 'CSI'
   , @FeatureID     = 'RS7786_4a'
   , @FeatureActive = @FeatureRS7786_4aActive OUTPUT
   , @InfoBar       = @InfoBar OUTPUT

IF @Severity <> 0
   RETURN @Severity

SET @MexicanCountryPackOn = CASE WHEN @FeatureCSIB_97762Active = 1 AND dbo.IsAddonAvailable('MexicanCountryPack') = 1 THEN 1 ELSE 0 END
--CSIB_97762 FM End

--CSIB_97762 Variables Start
DECLARE @ItemTaxedMatl ListYesNoType
--CSIB_97762 Variables End

IF @UserID IS NULL
   SELECT
     @UserCode = user_local.user_code
    ,@UserName = username
   FROM UserNames with (readuncommitted)
     INNER JOIN user_local with (readuncommitted)
       ON user_local.Userid = UserNames.Userid
   WHERE
     UserNames.UserName = dbo.UserNameSp()
ELSE
   SELECT
     @UserCode = user_local.user_code
    ,@UserName = username
   FROM UserNames with (readuncommitted)
     INNER JOIN user_local with (readuncommitted)
       ON user_local.Userid = UserNames.Userid
   WHERE
     UserNames.UserID = @UserID

DECLARE
    @PoRowPointer      RowPointerType
  , @PoExchRate        ExchRateType
  ,@FixedRate          ListYesNoType
  ,@PoType             PoTypeType
  ,@DutyVendNum        VendNumType
  ,@FreightVendNum     VendNumType
  ,@BrokerageVendNum   VendNumType
  ,@InsuranceVendNum   VendNumType
  ,@LocFrtVendNum      VendNumType
  ,@DutyCurrCode   CurrCodeType
  ,@FreightCurrCode     CurrCodeType
  ,@BrokcurrCode        CurrCodeType
  ,@InsuranceCurrCode   CurrCodeType
  ,@LocFrtCurrCode      CurrCodeType
  ,@VendExchRate        ExchRateType
  ,@VendCurrCode        CurrCodeType
  ,@VendLcrNum         VendLcrNumType
  ,@VendNum            VendNumType
  ,@ShipCode           ShipCodeType
  ,@VendorRowPointer   RowPointerType
  ,@PoPlaces             DecimalPlacesType
, @DomCurrPlaces DecimalPlacesType
, @DomRateIsDivisor ListYesNoType
, @PORateIsDivisor ListYesNoType
, @UseVendNum VendNumType
, @UsePlaces DecimalPlacesType
, @UseRateIsDivisor ListYesNoType
, @FreightPlaces DecimalPlacesType
, @DutyPlaces DecimalPlacesType
, @BrokeragePlaces DecimalPlacesType
, @InsurancePlaces DecimalPlacesType
, @LocFrtPlaces DecimalPlacesType
, @ParmsSite SiteType
, @ParmsPostJour ListYesNoType
, @ParmsEcReporting       ListYesNoType
, @ParmsAnalyticalLedger  ListYesNoType
, @JournalId JournalIdType
, @CurrparmsCurrCode CurrCodeType
, @UseQty QtyUnitType
, @ParmsEcConvFactor EcConvFactorType
, @PoitemWhse_Orig     WhseType
, @GRNFlag             int
, @ItemRcvdUnderPoQtyTolerance  TolerancePercentType
, @DomCost          AmountType
, @QtyReturned      QtyUnitType
, @QtyVouchered     QtyUnitType
, @ItemCost         CostPrcType
, @PoVchExchRate    ExchRateType
, @AvgExchRate      ExchRateType
, @PoapItemCost  CostPrcType
, @TBalAdj       AmtTotType
, @Today DateType
, @ForCost          AmountType
, @ForCostTotal     AmountType
, @DomCostTotal     AmountType
, @PoVchQtyReceived QtyUnitType
, @PoVchQtyVouchered QtyUnitType
, @PoVchRcvdDate    DateType
, @PoVchExtCost     AmountType
, @PoVchTotalQty    QtyUnitType
, @MatltranTransNum MatlTransNumType
, @PoapQtyReceived  QtyUnitType
, @PoapQtyReturned  QtyUnitType
, @AdjQty           QtyUnitType
, @CostItemAtWhse   ListYesNoType
, @PoitemUM UMType
, @PoitemRowPointer RowPointerType
, @ContainerItemRowPointer RowPointerType
, @ContainerItemQtyContained QtyUnitNoNegType
, @UsePOToleranceForNonInvItems ListYesNotype
, @PoParmsRcvdUnderPoQtyTolerance TolerancePercentType
, @PoParmsRcvdOverPoQtyTolerance TolerancePercentType
, @InvparmsPlacesQtyTot DecimalPlacesType
, @GrnNumNotNull    GrnNumType
, @ItemNotNull      ItemType
, @PoitemUMNotNull  UMType
, @LcRcptTotalDomAmount   AmountType
, @LcRcptTotalForAmount   AmountType
, @LcRcptExchRateCal      ExchRateType
, @LcRcptTotalQty         QtyUnitType
, @VendorRateIsDivisor    ListYesNoType
, @LcRcptAverage          AmountType
, @LcRcptAverageConv      AmountType
, @PoCurrCode             CurrCodeType
, @AnaInvAcct        AcctType
, @AnaInvAcctUnit1   UnitCode1Type
, @AnaInvAcctUnit2   UnitCode2Type
, @AnaInvAcctUnit3   UnitCode3Type
, @AnaInvAcctUnit4   UnitCode4Type
, @VoucherAcct       AcctType
, @VoucherAcctUnit1  UnitCode1Type
, @VoucherAcctUnit2  UnitCode2Type
, @VoucherAcctUnit3  UnitCode3Type
, @VoucherAcctUnit4  UnitCode4Type
, @NegFlag           ListYesNoType
, @RetentionDays     RetentionDaysType
, @TransDateDateOnly DATE

declare @poitems table (
  RowPointer RowPointerType
, po_release PoReleaseType
, cons_num ConsignmentsType
, unit_weight UnitWeightType
, stat PoitemStatType
, rcvd_date DateType
, qty_ordered QtyUnitNoNegType
, qty_received QtyUnitNoNegType
, qty_returned QtyUnitNoNegType
, qty_rejected QtyUnitNoNegType
, export_value AmountType
, voucher_cost AmountType
, item_cost CostPrcType
, unit_mat_cost CostPrcType
, unit_duty_cost CostPrcType
, unit_freight_cost CostPrcType
, unit_brokerage_cost CostPrcType
, unit_insurance_cost CostPrcType
, unit_loc_frt_cost CostPrcType
, item_cost_conv CostPrcType
, unit_mat_cost_conv CostPrcType
, unit_duty_cost_conv CostPrcType
, unit_freight_cost_conv CostPrcType
, unit_brokerage_cost_conv CostPrcType
, unit_insurance_cost_conv CostPrcType
, unit_loc_frt_cost_conv CostPrcType
, manufacturer_id ManufacturerIdType
, manufacturer_item ManufacturerItemType
)

SELECT @ParmsSite = parms.site
, @ParmsPostJour = parms.post_jour
, @ParmsEcReporting       = parms.ec_reporting
, @ParmsAnalyticalLedger  = parms.analytical_ledger
, @ParmsEcConvFactor = parms.ec_conv_fact
FROM parms WITH (readuncommitted)

IF @CallFrom = 'POReceivingListProcessSp'
BEGIN
   EXEC dbo.InitSessionContextWithUserSp
        @ContextName = 'PoReceivingTrxPostSp'
      , @SessionID   = @ID OUTPUT
      , @Site        = @ParmsSite
      , @UserName    = @UserName
END

DECLARE
  @ControlPrefix JourControlPrefixType
, @ControlSite SiteType
, @ControlYear FiscalYearType
, @ControlPeriod FinPeriodType
, @ControlNumber LastTranType

SET @Today = dbo.GetSiteDate(GETDATE())
SET @TransDateDateOnly = @TransDate

select @CurrparmsCurrCode = currparms.curr_code
from currparms with (readuncommitted)

SELECT
  @DomCurrPlaces = currency.places
, @DomRateIsDivisor = currency.rate_is_divisor
FROM currency WITH (READUNCOMMITTED)
WHERE currency.curr_code = @CurrparmsCurrCode

SELECT
    @PoRowPointer      = po.RowPointer
  , @PoExchRate        = po.exch_rate
  , @FixedRate         = po.fixed_rate
  , @PoType            = po.type
  , @DutyVendNum       = po.duty_vend_num
  , @FreightVendNum    = po.freight_vend_num
  , @BrokerageVendNum  = po.brokerage_vend_num
  , @InsuranceVendNum  = po.ins_vend_num
  , @LocFrtVendNum     = po.loc_frt_vend_num
  , @VendLcrNum        = po.vend_lcr_num
  , @VendNum           = po.vend_num
  , @ShipCode          = vendor.ship_code
  , @VendorRowPointer  = vendor.RowPointer
  , @PoCurrCode = po.curr_code
FROM po WITH (UPDLOCK)
  LEFT OUTER JOIN vendor with (readuncommitted)
     ON vendor.vend_num = po.vend_num
WHERE
  po.po_num = @PoNum

IF @PoRowPointer IS NULL
BEGIN
  EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                             , 'E=NoExist1'
                             , '@po'
                             , '@po.po_num'
                           , @PoNum
  GOTO EOF
END

-- Special zero record check simulates Progress default behavior of:
--    FIND vendor OF po NO-LOCK.  /* ON-ERROR UNDO, LEAVE */
-- IF no vendor record but po.vend_num has a value:
IF @VendorRowPointer IS NULL AND @VendNum IS NOT NULL
BEGIN
  EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                             , 'E=NoExist1'
                             , '@vendor'
                             , '@vendor.vend_num'
                             , @VendNum
  GOTO EOF
END

IF @VendNum IS NULL or @PoCurrCode = @CurrparmsCurrCode
begin
   set @PoCurrCode = @CurrparmsCurrCode
   set @PoPlaces = @DomCurrPlaces
   set @PORateIsDivisor = @DomRateIsDivisor
end
else
   select @PoPlaces = places
   , @PORateIsDivisor = rate_is_divisor
   from currency with (readuncommitted)
   where curr_code = @PoCurrCode

DECLARE
  @ExchRate   ExchRateType

IF @FixedRate <> 0
  SET @ExchRate = @PoExchRate
else if @PoCurrCode = @CurrparmsCurrCode
   set @ExchRate = 1
ELSE
BEGIN
   -- Calculate Exchange Rate based on Trans Date
   SET @ExchRate =   NULL
   EXEC @Severity = dbo.CurrCnvtSp     @CurrCode       = @PoCurrCode
                    , @FromDomestic   = 0
                    , @UseBuyRate     = 1
                    , @RoundResult    = 0
                    , @Date           = @TransDate
                    , @TRate          = @ExchRate       OUTPUT
                    , @Infobar        = @Infobar OUTPUT
                    , @Amount1        = 1                        -- Don't care
                    , @Result1        = null
                     , @Site = @ParmsSite
                     , @DomCurrCode = @CurrparmsCurrCode

   IF @Severity <> 0
      GOTO EOF
END


Set @VendCurrCode = @PoCurrCode
Set @VendExchRate = @ExchRate

UPDATE po
SET po.received = 1
WHERE po.RowPointer     = @PoRowPointer
  AND po.received   = 0

select @CostItemAtWhse = cost_item_at_whse
      ,@InvparmsPlacesQtyTot = places_qty_tot
, @NegFlag           = invparms.neg_flag
, @RetentionDays     = invparms.retention_days
from dbo.invparms with (readuncommitted) where parm_key = 0


DECLARE
    @ItemRowPointer          RowPointerType
  , @ItemUnitWeight          ItemWeightType
  , @ItemCostType            CostTypeType
  , @ItemCostMethod          CostMethodType
  , @ItemUnitDutyCost        CostPrcType
  , @ItemUnitFreightCost     CostPrcType
  , @ItemUnitBrokerageCost   CostPrcType
  , @ItemUnitInsuranceCost   CostPrcType
  , @ItemUnitLocFrtCost      CostPrcType
  , @ProductCode             ProductCodeType
  , @SerialTracked           ListYesNoType
  , @LotTracked              ListYesNoType
  , @PoitemPreassignLots     ListYesNoType
  , @PoitemPreassignSerials  ListYesNoType
  , @ItemMatlCost            CostPrcType
  , @ItemLbrCost             CostPrcType
  , @ItemFovhdCost           CostPrcType
  , @ItemVovhdCost           CostPrcType
  , @ItemOut                 CostPrcType
  , @ItemUnitCost            CostPrcType
  , @ShelfLife               ShelfLifeType
  , @ItemTaxFreeMatl         ListYesNoType
  , @ItemRevisionTracked     ListYesNoType
  , @ItemLotTracked          ListYesNoType
  , @ItemReservable          ListYesNoType
  , @ItemUM                  UMType
  , @ItemPMTCode             PMTCodeType
  , @PItemItem               ItemType
  , @PItemWhse               WhseType
  , @QtyShipped              QtyUnitType

SELECT @PItemItem = poitem.item
      ,@PItemWhse = poitem.whse
FROM dbo.poitem
WHERE po_num = @PoNum and po_line = @PoLine and po_release = @PoRelease

-- if costing of an Item is at the Whse level
IF @CostItemAtWhse = 1
BEGIN
   SELECT
       @ItemRowPointer          = item.RowPointer
     , @ItemUnitWeight          = item.unit_weight
     , @ItemCostType            = item.cost_type
     , @ItemCostMethod          = item.cost_method
     , @ItemUnitDutyCost        = itemwhse.unit_duty_cost
     , @ItemUnitFreightCost     = itemwhse.unit_freight_cost
     , @ItemUnitBrokerageCost   = itemwhse.unit_brokerage_cost
     , @ItemUnitInsuranceCost   = itemwhse.unit_insurance_cost
     , @ItemUnitLocFrtCost      = itemwhse.unit_loc_frt_cost
     , @ProductCode             = item.product_code
     , @SerialTracked           = item.serial_tracked
     , @LotTracked              = item.lot_tracked
     , @ItemMatlCost            = itemwhse.matl_cost
     , @ItemLbrCost             = itemwhse.lbr_cost
     , @ItemFovhdCost           = itemwhse.fovhd_cost
     , @ItemVovhdCost           = itemwhse.vovhd_cost
     , @ItemOut                 = itemwhse.out_cost
     , @ItemUnitCost            = itemwhse.unit_cost
     , @ShelfLife               = item.shelf_life
     , @ItemTaxFreeMatl         = item.tax_free_matl
     , @ItemRcvdUnderPoQtyTolerance = item.rcvd_under_po_qty_tolerance
     , @ItemRevisionTracked     = item.track_ecn
     , @ItemLotTracked          = item.lot_tracked
     , @ItemContent             = item.item_content
     , @ItemReservable          = item.reservable
     , @ItemUM                  = item.u_m
     , @ItemPMTCode             = item.p_m_t_code
     , @ItemTaxedMatl           = item.taxed_matl
   FROM item
      inner join itemwhse on itemwhse.item = item.item
   WHERE
     item.item = @Item
     and itemwhse.whse = @PItemWhse
END
ELSE
BEGIN
       SELECT
       @ItemRowPointer          = item.RowPointer
     , @ItemUnitWeight          = item.unit_weight
     , @ItemCostType            = item.cost_type
     , @ItemCostMethod          = item.cost_method
     , @ItemUnitDutyCost        = item.unit_duty_cost
     , @ItemUnitFreightCost     = item.unit_freight_cost
     , @ItemUnitBrokerageCost   = item.unit_brokerage_cost
     , @ItemUnitInsuranceCost   = item.unit_insurance_cost
     , @ItemUnitLocFrtCost      = item.unit_loc_frt_cost
     , @ProductCode             = item.product_code
     , @SerialTracked           = item.serial_tracked
     , @LotTracked              = item.lot_tracked
     , @ItemMatlCost            = item.matl_cost
     , @ItemLbrCost             = item.lbr_cost
     , @ItemFovhdCost           = item.fovhd_cost
     , @ItemVovhdCost           = item.vovhd_cost
     , @ItemOut                 = item.out_cost
     , @ItemUnitCost            = item.unit_cost
     , @ShelfLife               = item.shelf_life
     , @ItemTaxFreeMatl         = item.tax_free_matl
     , @ItemRcvdUnderPoQtyTolerance = item.rcvd_under_po_qty_tolerance
     , @ItemRevisionTracked     = item.track_ecn
     , @ItemLotTracked          = item.lot_tracked
     , @ItemContent             = item.item_content
     , @ItemReservable          = item.reservable
     , @ItemUM                  = item.u_m
     , @ItemPMTCode             = item.p_m_t_code
     , @ItemTaxedMatl           = item.taxed_matl
   FROM item
   WHERE
     item.item = @Item
END

IF @FeatureRS7786_4aActive = 1 AND @ItemRowPointer IS NOT NULL
BEGIN
   DECLARE @MFGWhse WhseType
   
   SELECT @MFGWhse = plant.mfg_whse FROM plant WITH (READUNCOMMITTED)
      INNER JOIN whse WITH (READUNCOMMITTED) ON whse.plant = plant.plant
      WHERE whse.whse = @PItemWhse
      
   IF @MFGWhse IS NULL
      SELECT @MFGWhse = invparms.def_whse
         FROM invparms WITH (READUNCOMMITTED)
         WHERE parm_key = 0

   SELECT @ItemPMTCode = itemwhse.p_m_t_code
      FROM itemwhse WITH (READUNCOMMITTED)
      WHERE item = @Item AND whse = @MFGWhse
END

IF @ItemRowPointer IS NULL
  SET @ItemUnitWeight = 0

SELECT
    @UsePOToleranceForNonInvItems = isnull(poparms.use_rcvd_po_qty_tolerances_for_non_inv_items,0)
   ,@PoParmsRcvdOverPoQtyTolerance = poparms.rcvd_over_po_qty_tolerance
   ,@PoParmsRcvdUnderPoQtyTolerance = poparms.rcvd_under_po_qty_tolerance
, @AnaInvAcct        = poparms.ana_inv_acct
, @AnaInvAcctUnit1   = poparms.ana_inv_acct_unit1
, @AnaInvAcctUnit2   = poparms.ana_inv_acct_unit2
, @AnaInvAcctUnit3   = poparms.ana_inv_acct_unit3
, @AnaInvAcctUnit4   = poparms.ana_inv_acct_unit4
, @VoucherAcct       = poparms.voucher_acct
, @VoucherAcctUnit1  = poparms.voucher_acct_unit1
, @VoucherAcctUnit2  = poparms.voucher_acct_unit2
, @VoucherAcctUnit3  = poparms.voucher_acct_unit3
, @VoucherAcctUnit4  = poparms.voucher_acct_unit4
 FROM poparms with (readuncommitted)

IF @ItemRowPointer IS NULL and @UsePOToleranceForNonInvItems = 1
  SET @ItemRcvdUnderPoQtyTolerance = @PoParmsRcvdUnderPoQtyTolerance

DECLARE
  @VchCost CostPrcType

SET @VchCost = @Material

DECLARE
    @TaxparmsTwoExchRates ListYesNoType
  , @TaxparmsRowpointer   RowPointerType
  , @SerialRowpointer     RowPointerType
  , @SerialRefType        RefTypeOType
  , @SerialRef_Num        CoJobProjTrnNumType
  , @SerialRefLine        CoLineType
  , @SerialRefRelease     CoReleaseType
  , @SerialStat           SerialStatusType
  , @SerialLot            LotType
  , @SerialLoc            LocType
  , @SerialWhse           WhseType
  , @SerialGrnNum         GrnNumType
  , @SerialGrnLine        GrnLineType
  , @SerialVendNum        VendNumType
  , @SerialSerNum         SerNumType
  , @SerialItem           ItemType
  , @SerialCreateDate     DateType
  , @SerialPurgeDate      DateType
  , @SerialExpDate        DateType
  , @SerialManufacturedDate DateType
  , @SerialTrxRestrictCode TransRestrictionCodeType
  , @SsdRowpointer        RowPointerType
  , @SsdTransDate         DateType
  , @SsdTransIndicator    TransIndicatorType
  , @SsdRefType           SsdRefTypeType
  , @SsdRefNum            CoCustPoProjRmaTrnVendNumType
  , @SsdRefLineSuf        CoLineProjTaskPoRmaTrnLineInvNumVoucherType
  , @SsdRefRelease        CoPoReleaseArInvSeqType
  , @SsdDateSeq           DateSeqType
  , @SsdTransQty          QtyUnitType
  , @SsdUnitWeight        UnitWeightType
  , @SsdCurrCode          CurrCodeType
  , @SsdForeignValue      AmountType
  , @SsdExchRate          ExchRateType
  , @SsdExportValue       AmountType
  , @SsdSupplQty          QtyPerType
  , @SsdCommCode          CommodityCodeType
  , @SsdTransNat          TransNatType
  , @SsdTransNat2         TransNat2Type
  , @SsdProcessInd        ProcessIndType
  , @SsdDelterm           DeltermType
  , @SsdOrigin            EcCodeType
  , @SsdEcCode            EcCodeType
  , @SsdTransport         TransportType
  , @SsdPrinted           ListYesNoType
  , @SsdTaxDistrict       TaxDistrictType
  , @SsdPortOfEntry       PortOfEntryType
  , @SsdStatValue         AmountType
  , @SsdVendNum           VendNumType
  , @TmpSerSerNum         SerNumType
  , @TmpSerManufacturedDate   DateType
  , @TmpSerExpDate        DateType
  , @TmpSerTrxRestrictCode TransRestrictionCodeType
  , @TmpSerRowpointer     RowPointerType
  , @CommodityRowpointer  RowPointerType
  , @CommoditySupplQtyReq ListYesNoType
  , @CommodityCommCode    CommodityCodeType
  , @PoRcptRowpointer     RowPointerType
  , @PoRcptItemCost       CostPrcType
  , @PoRcptQtyReturned    QtyUnitType
  , @PoRcptQtyReceived    QtyUnitType
  , @PoRcptByCons         ListYesNoType
  , @PoRcptPoNum          PoNumType
  , @PoRcptPoLine         PoLineType
  , @PoRcptPoRelease      PoReleaseType
  , @PoRcptRcvdDate       DateType
  , @PoRcptDateSeq        DateSeqType
  , @PoRcptQtyVouchered   QtyUnitType
  , @PoRcptExchRate       ExchRateType
  , @ReasonTransIndicator TransIndicatorType
  , @ReasonTransNat       TransNatType
  , @ReasonTransNat2      TransNat2Type
  , @ReasonRowpointer     RowPointerType
  , @TransExportValuetoDom  ListYesNoType
DECLARE
    @LcRcptRowPointerFreight RowPointerType
  , @LcRcptUnitCostFreight CostPrcType
  , @LcRcptVendNumFreight VendNumType
  , @LcRcptExchRateFreight ExchRateType
  , @LcCurrCodeFreight CurrCodeType

  , @LcRcptRowPointerDuty RowPointerType
  , @LcRcptUnitCostDuty CostPrcType
  , @LcRcptVendNumDuty VendNumType
  , @LcRcptExchRateDuty ExchRateType
  , @LcCurrCodeDuty CurrCodeType

  , @LcRcptRowPointerBrokerage RowPointerType
  , @LcRcptUnitCostBrokerage CostPrcType
  , @LcRcptVendNumBrokerage VendNumType
  , @LcRcptExchRateBrokerage ExchRateType
  , @LcCurrCodeBrokerage CurrCodeType

  , @LcRcptRowPointerInsurance RowPointerType
  , @LcRcptUnitCostInsurance CostPrcType
  , @LcRcptVendNumInsurance VendNumType
  , @LcRcptExchRateInsurance ExchRateType
  , @LcCurrCodeInsurance CurrCodeType

  , @LcRcptRowPointerLocFrt RowPointerType
  , @LcRcptUnitCostLocFrt CostPrcType
  , @LcRcptVendNumLocFrt VendNumType
  , @LcRcptExchRateLocFrt ExchRateType
  , @LcCurrCodeLocFrt CurrCodeType

, @LcRcptVoucheredFreight ListYesNoType
, @LcRcptVoucheredDuty ListYesNoType
, @LcRcptVoucheredBrokerage ListYesNoType
, @LcRcptVoucheredInsurance ListYesNoType
, @LcRcptVoucheredLocFrt ListYesNoType
SET @TransExportValuetoDom = 0
if @GrnNum is not null
   select
     @DutyCurrCode = isnull(vendorD.curr_code, vendorG.curr_code)
   , @FreightCurrCode = isnull(vendorF.curr_code, vendorG.curr_code)
   , @BrokCurrCode = isnull(vendorB.curr_code, vendorG.curr_code)
   , @InsuranceCurrCode = isnull(vendorI.curr_code, vendorG.curr_code)
   , @LocFrtCurrCode = isnull(vendorL.curr_code, vendorG.curr_code)
   from grn_hdr
      inner join vendor as vendorG with (readuncommitted) on
         vendorG.vend_num = grn_hdr.vend_num
      left outer join vendor as vendorD with (readuncommitted) on
         vendorD.vend_num = grn_hdr.duty_vend_num
      left outer join vendor as vendorF with (readuncommitted) on
         vendorF.vend_num = grn_hdr.freight_vend_num
      left outer join vendor as vendorB with (readuncommitted) on
         vendorB.vend_num = grn_hdr.brokerage_vend_num
      left outer join vendor as vendorI with (readuncommitted) on
         vendorI.vend_num = grn_hdr.ins_vend_num
      left outer join vendor as vendorL with (readuncommitted) on
         vendorL.vend_num = grn_hdr.loc_frt_vend_num
   where grn_hdr.grn_num = @GrnNum
else
   select
     @DutyCurrCode = coalesce(vendorD.curr_code, vendorP.curr_code, @CurrparmsCurrCode)
   , @FreightCurrCode = coalesce(vendorF.curr_code, vendorP.curr_code, @CurrparmsCurrCode)
   , @BrokCurrCode = coalesce(vendorB.curr_code, vendorP.curr_code, @CurrparmsCurrCode)
   , @InsuranceCurrCode = coalesce(vendorI.curr_code, vendorP.curr_code, @CurrparmsCurrCode)
   , @LocFrtCurrCode = coalesce(vendorL.curr_code, vendorP.curr_code, @CurrparmsCurrCode)
   from po
      left outer join vendor as vendorP with (readuncommitted) on
         vendorP.vend_num = po.vend_num
      left outer join vendor as vendorD with (readuncommitted) on
         vendorD.vend_num = po.duty_vend_num
      left outer join vendor as vendorF with (readuncommitted) on
         vendorF.vend_num = po.freight_vend_num
      left outer join vendor as vendorB with (readuncommitted) on
         vendorB.vend_num = po.brokerage_vend_num
      left outer join vendor as vendorI with (readuncommitted) on
         vendorI.vend_num = po.ins_vend_num
      left outer join vendor as vendorL with (readuncommitted) on
         vendorL.vend_num = po.loc_frt_vend_num
   where po.po_num = @PoNum

insert into @poitems
select
  RowPointer
, po_release
, cons_num
, unit_weight
, stat
, rcvd_date
, qty_ordered
, qty_received
, qty_returned
, qty_rejected
, export_value
, voucher_cost
, item_cost
, unit_mat_cost
, unit_duty_cost
, unit_freight_cost
, unit_brokerage_cost
, unit_insurance_cost
, unit_loc_frt_cost
, item_cost_conv
, unit_mat_cost_conv
, unit_duty_cost_conv
, unit_freight_cost_conv
, unit_brokerage_cost_conv
, unit_insurance_cost_conv
, unit_loc_frt_cost_conv
, manufacturer_id
, manufacturer_item
from poitem
where poitem.po_num = @PoNum
and poitem.po_line  = @PoLine
and ((@PoType = 'B' AND @PoRelease = 0 and poitem.stat = 'O')
   or poitem.po_release = @PoRelease)

exec dbo.DefineVariableSp
  @VariableName  = 'SkipSumPo'
, @VariableValue = '1'
, @Infobar       = @Infobar OUTPUT

IF @QtyToReceive < 0 OR @Return <> 0
BEGIN
  DECLARE
     @TAdjQty QtyUnitType

  SET @TAdjQty = @QtyToReceive
  SET @PoRcptRowpointer = NULL
  SET @TranDateRecordFind = 0

  IF (@ItemRowPointer IS NOT NULL) AND @ItemCostMethod = 'F'
  BEGIN
      IF @GrnNum IS NOT NULL
      BEGIN
           SELECT TOP 1
             @PoRcptRowpointer     = po_rcpt.rowpointer
           , @PoRcptItemCost       = po_rcpt.item_cost
           , @PoRcptQtyReturned    = po_rcpt.qty_returned
           , @PoRcptQtyReceived    = po_rcpt.qty_received
           , @PoRcptByCons         = po_rcpt.by_cons
           , @PoRcptPoNum          = po_rcpt.po_num
           , @PoRcptPoLine         = po_rcpt.po_line
           , @PoRcptPoRelease      = po_rcpt.po_release
           , @PoRcptRcvdDate       = po_rcpt.rcvd_date
           , @PoRcptDateSeq        = po_rcpt.date_seq
           , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
        FROM po_rcpt
        WHERE
           po_rcpt.po_num          = @PoNum
           AND po_rcpt.po_line     = @PoLine
           AND po_rcpt.po_release  = @PoRelease
         and po_rcpt.grn_num = @GrnNum
         and po_rcpt.grn_line = @GrnLine
         AND CAST(po_rcpt.rcvd_date AS DATE) = @TransDateDateOnly
        ORDER BY
             po_rcpt.po_num
           , po_rcpt.po_line
           , po_rcpt.po_release
           , po_rcpt.rcvd_date
           , po_rcpt.date_seq

        IF @@rowcount <> 1
           SET @PoRcptRowpointer = NULL
        ELSE
           SET @TranDateRecordFind = 1

        IF @PoRcptRowpointer IS NULL
           SELECT TOP 1
             @PoRcptRowpointer     = po_rcpt.rowpointer
           , @PoRcptItemCost       = po_rcpt.item_cost
           , @PoRcptQtyReturned    = po_rcpt.qty_returned
           , @PoRcptQtyReceived    = po_rcpt.qty_received
           , @PoRcptByCons         = po_rcpt.by_cons
           , @PoRcptPoNum          = po_rcpt.po_num
           , @PoRcptPoLine         = po_rcpt.po_line
           , @PoRcptPoRelease      = po_rcpt.po_release
           , @PoRcptRcvdDate       = po_rcpt.rcvd_date
           , @PoRcptDateSeq        = po_rcpt.date_seq
           , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
        FROM po_rcpt
        WHERE
           po_rcpt.po_num          = @PoNum
           AND po_rcpt.po_line     = @PoLine
           AND po_rcpt.po_release  = @PoRelease
         and po_rcpt.grn_num = @GrnNum
         and po_rcpt.grn_line = @GrnLine
         AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
        ORDER BY
             po_rcpt.po_num
           , po_rcpt.po_line
           , po_rcpt.po_release
           , po_rcpt.rcvd_date
           , po_rcpt.date_seq
     END
     ELSE
     BEGIN
     SELECT TOP 1
          @PoRcptRowpointer     = po_rcpt.rowpointer
        , @PoRcptItemCost       = po_rcpt.item_cost
        , @PoRcptQtyReturned    = po_rcpt.qty_returned
        , @PoRcptQtyReceived    = po_rcpt.qty_received
        , @PoRcptByCons         = po_rcpt.by_cons
        , @PoRcptPoNum          = po_rcpt.po_num
        , @PoRcptPoLine         = po_rcpt.po_line
        , @PoRcptPoRelease      = po_rcpt.po_release
        , @PoRcptRcvdDate       = po_rcpt.rcvd_date
        , @PoRcptDateSeq        = po_rcpt.date_seq
        , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
        , @GrnNum               = po_rcpt.grn_num
        , @GrnLine              = po_rcpt.grn_line
     FROM po_rcpt
     WHERE
        po_rcpt.po_num          = @PoNum
        AND po_rcpt.po_line     = @PoLine
        AND po_rcpt.po_release  = @PoRelease
        AND CAST(po_rcpt.rcvd_date AS DATE) = @TransDateDateOnly
     ORDER BY
           po_rcpt.grn_num -- force NULL to the top
        , po_rcpt.po_num
        , po_rcpt.po_line
        , po_rcpt.po_release
        , po_rcpt.rcvd_date
        , po_rcpt.date_seq

     IF @@rowcount <> 1
        SET @PoRcptRowpointer = NULL
     ELSE
        SET @TranDateRecordFind = 1

     IF @PoRcptRowpointer IS NULL
     SELECT TOP 1
          @PoRcptRowpointer     = po_rcpt.rowpointer
        , @PoRcptItemCost       = po_rcpt.item_cost
        , @PoRcptQtyReturned    = po_rcpt.qty_returned
        , @PoRcptQtyReceived    = po_rcpt.qty_received
        , @PoRcptByCons         = po_rcpt.by_cons
        , @PoRcptPoNum          = po_rcpt.po_num
        , @PoRcptPoLine         = po_rcpt.po_line
        , @PoRcptPoRelease      = po_rcpt.po_release
        , @PoRcptRcvdDate       = po_rcpt.rcvd_date
        , @PoRcptDateSeq        = po_rcpt.date_seq
        , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
        , @GrnNum               = po_rcpt.grn_num
        , @GrnLine              = po_rcpt.grn_line
     FROM po_rcpt
     WHERE
        po_rcpt.po_num          = @PoNum
        AND po_rcpt.po_line     = @PoLine
        AND po_rcpt.po_release  = @PoRelease
        AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
     ORDER BY
           po_rcpt.grn_num -- force NULL to the top
        , po_rcpt.po_num
        , po_rcpt.po_line
        , po_rcpt.po_release
        , po_rcpt.rcvd_date
        , po_rcpt.date_seq
     IF @GrnNum IS NOT NULL
         SET @GRNExists =1
     END

  END
  ELSE
  BEGIN
      IF @GrnNum IS NOT NULL
      BEGIN
           SELECT TOP 1
             @PoRcptRowpointer     = po_rcpt.rowpointer
           , @PoRcptItemCost       = po_rcpt.item_cost
           , @PoRcptQtyReturned    = po_rcpt.qty_returned
           , @PoRcptQtyReceived    = po_rcpt.qty_received
           , @PoRcptByCons         = po_rcpt.by_cons
           , @PoRcptPoNum          = po_rcpt.po_num
           , @PoRcptPoLine         = po_rcpt.po_line
           , @PoRcptPoRelease      = po_rcpt.po_release
           , @PoRcptRcvdDate       = po_rcpt.rcvd_date
           , @PoRcptDateSeq        = po_rcpt.date_seq
           , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
        FROM po_rcpt
        WHERE
           po_rcpt.po_num          = @PoNum
           AND po_rcpt.po_line     = @PoLine
           AND po_rcpt.po_release  = @PoRelease
         and po_rcpt.grn_num = @GrnNum
         and po_rcpt.grn_line = @GrnLine
         AND CAST(po_rcpt.rcvd_date AS DATE) = @TransDateDateOnly
        ORDER BY
             po_rcpt.po_num     DESC
           , po_rcpt.po_line    DESC
           , po_rcpt.po_release DESC
           , po_rcpt.rcvd_date  DESC
           , po_rcpt.date_seq   DESC

        IF @@rowcount <> 1
           SET @PoRcptRowpointer = NULL
        ELSE
           SET @TranDateRecordFind = 1

        IF @PoRcptRowpointer IS NULL
           SELECT TOP 1
             @PoRcptRowpointer     = po_rcpt.rowpointer
           , @PoRcptItemCost       = po_rcpt.item_cost
           , @PoRcptQtyReturned    = po_rcpt.qty_returned
           , @PoRcptQtyReceived    = po_rcpt.qty_received
           , @PoRcptByCons         = po_rcpt.by_cons
           , @PoRcptPoNum          = po_rcpt.po_num
           , @PoRcptPoLine         = po_rcpt.po_line
           , @PoRcptPoRelease      = po_rcpt.po_release
           , @PoRcptRcvdDate       = po_rcpt.rcvd_date
           , @PoRcptDateSeq        = po_rcpt.date_seq
           , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
        FROM po_rcpt
        WHERE
           po_rcpt.po_num          = @PoNum
           AND po_rcpt.po_line     = @PoLine
           AND po_rcpt.po_release  = @PoRelease
         and po_rcpt.grn_num = @GrnNum
         and po_rcpt.grn_line = @GrnLine
         AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
        ORDER BY
             po_rcpt.po_num     DESC
           , po_rcpt.po_line    DESC
           , po_rcpt.po_release DESC
           , po_rcpt.rcvd_date  DESC
           , po_rcpt.date_seq   DESC
     END
     ELSE
     BEGIN
     SELECT TOP 1
          @PoRcptRowpointer     = po_rcpt.rowpointer
        , @PoRcptItemCost       = po_rcpt.item_cost
        , @PoRcptQtyReturned    = po_rcpt.qty_returned
        , @PoRcptQtyReceived    = po_rcpt.qty_received
        , @PoRcptByCons         = po_rcpt.by_cons
        , @PoRcptPoNum          = po_rcpt.po_num
        , @PoRcptPoLine         = po_rcpt.po_line
        , @PoRcptPoRelease      = po_rcpt.po_release
        , @PoRcptRcvdDate       = po_rcpt.rcvd_date
        , @PoRcptDateSeq        = po_rcpt.date_seq
        , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
        , @GrnNum               = po_rcpt.grn_num
        , @GrnLine              = po_rcpt.grn_line
     FROM po_rcpt
     WHERE
        po_rcpt.po_num          = @PoNum
        AND po_rcpt.po_line     = @PoLine
        AND po_rcpt.po_release  = @PoRelease
        AND CAST(po_rcpt.rcvd_date AS DATE) = @TransDateDateOnly
     ORDER BY
           po_rcpt.grn_num asc -- force NULL to the top
        , po_rcpt.po_num desc
        , po_rcpt.po_line desc
        , po_rcpt.po_release desc
        , po_rcpt.rcvd_date desc
        , po_rcpt.date_seq desc

     IF @@rowcount <> 1
        SET @PoRcptRowpointer = NULL
     ELSE
        SET @TranDateRecordFind = 1

     IF @PoRcptRowpointer IS NULL
     SELECT TOP 1
          @PoRcptRowpointer     = po_rcpt.rowpointer
        , @PoRcptItemCost       = po_rcpt.item_cost
        , @PoRcptQtyReturned    = po_rcpt.qty_returned
        , @PoRcptQtyReceived    = po_rcpt.qty_received
        , @PoRcptByCons         = po_rcpt.by_cons
        , @PoRcptPoNum          = po_rcpt.po_num
        , @PoRcptPoLine         = po_rcpt.po_line
        , @PoRcptPoRelease      = po_rcpt.po_release
        , @PoRcptRcvdDate       = po_rcpt.rcvd_date
        , @PoRcptDateSeq        = po_rcpt.date_seq
        , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
        , @GrnNum               = po_rcpt.grn_num
        , @GrnLine              = po_rcpt.grn_line
     FROM po_rcpt
     WHERE
        po_rcpt.po_num          = @PoNum
        AND po_rcpt.po_line     = @PoLine
        AND po_rcpt.po_release  = @PoRelease
        AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
     ORDER BY
           po_rcpt.grn_num asc -- force NULL to the top
        , po_rcpt.po_num desc
        , po_rcpt.po_line desc
        , po_rcpt.po_release desc
        , po_rcpt.rcvd_date desc
        , po_rcpt.date_seq desc
     IF @GrnNum IS NOT NULL
         SET @GRNExists =1
     END

  END

  IF @Return <> 0 AND (@PoRcptRowpointer IS NOT NULL)
     SET @Cost = @PoRcptItemCost

  IF @PoRcptRowpointer IS NOT NULL
     SET @VchCost = @PoRcptItemCost

   SET @PoapItemCost = case when @PoRcptRowpointer IS NOT NULL then @PoRcptItemCost else @Material end

  WHILE (@PoRcptRowpointer IS NOT NULL)
  BEGIN
     select
       @LcRcptUnitCostFreight = unit_freight_cost
     , @LcRcptUnitCostDuty = unit_duty_cost
     , @LcRcptUnitCostBrokerage = unit_brokerage_cost
     , @LcRcptUnitCostInsurance = unit_insurance_cost
     , @LcRcptUnitCostLocFrt = unit_loc_frt_cost
     , @PoRcptExchRate = exch_rate
     from po_rcpt
     where RowPointer = @PoRcptRowpointer

     -- Freight
     set @LcRcptRowPointerFreight = null
     set @LcRcptVendNumFreight = null
     set @GrnNumNotNull = ISNULL(@GrnNum, '')
     select @LcRcptRowPointerFreight = RowPointer
     , @LcRcptVendNumFreight = vend_num
     , @LcRcptExchRateFreight = exch_rate
     , @LcRcptVoucheredFreight = vouchered
     from lc_rcpt
     where lc_rcpt.ref_num      = @PoRcptPoNum
     and lc_rcpt.ref_line_suf   = @PoRcptPoLine
     and lc_rcpt.ref_release    = @PoRcptPoRelease
     and lc_rcpt.ref_type       = 'P'
     and lc_rcpt.rcvd_date      = @PoRcptRcvdDate
     and lc_rcpt.date_seq       = @PoRcptDateSeq
     and (lc_rcpt.grn_num = @GrnNumNotNull OR (lc_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
     and lc_rcpt.lc_type = 'F'

     if @LcRcptRowPointerFreight is not null
     begin
         if @LcRcptVendNumFreight is not null
         begin
            set @LcCurrCodeFreight = null
            select @LcCurrCodeFreight = curr_code
            from vendor with (readuncommitted)
            where vend_num = @LcRcptVendNumFreight

            if @CurrparmsCurrCode != @PoCurrCode
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @PoCurrCode
               , @FromDomestic = 0
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @PoRcptExchRate
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostFreight
               , @Result1 = @LcRcptUnitCostFreight OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            if @Severity > 0
               goto EOF

            if @CurrparmsCurrCode != @LcCurrCodeFreight
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @LcCurrCodeFreight
               , @FromDomestic = 1
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @LcRcptExchRateFreight
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostFreight
               , @Result1 = @LcRcptUnitCostFreight OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            set @FreightExchRate = @LcRcptExchRateFreight

            if @Severity > 0
               goto EOF
         end
     end

     -- Duty
     set @LcRcptRowPointerDuty = null
     set @LcRcptVendNumDuty = null
     select @LcRcptRowPointerDuty = RowPointer
     , @LcRcptVendNumDuty = vend_num
     , @LcRcptExchRateDuty = exch_rate
     , @LcRcptVoucheredDuty = vouchered
     from lc_rcpt
     where lc_rcpt.ref_num      = @PoRcptPoNum
     and lc_rcpt.ref_line_suf   = @PoRcptPoLine
     and lc_rcpt.ref_release    = @PoRcptPoRelease
     and lc_rcpt.ref_type       = 'P'
     and lc_rcpt.rcvd_date      = @PoRcptRcvdDate
     and lc_rcpt.date_seq       = @PoRcptDateSeq
     and (lc_rcpt.grn_num = @GrnNumNotNull OR (lc_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
     and lc_rcpt.lc_type = 'D'

     if @LcRcptRowPointerDuty is not null
     begin
         if @LcRcptVendNumDuty is not null
         begin
            set @LcCurrCodeDuty = null
            select @LcCurrCodeDuty = curr_code
            from vendor with (readuncommitted)
            where vend_num = @LcRcptVendNumDuty

            if @CurrparmsCurrCode != @PoCurrCode
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @PoCurrCode
               , @FromDomestic = 0
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @PoRcptExchRate
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostDuty
               , @Result1 = @LcRcptUnitCostDuty OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            if @Severity > 0
               goto EOF

            if @CurrparmsCurrCode != @LcCurrCodeDuty
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @LcCurrCodeDuty
               , @FromDomestic = 1
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @LcRcptExchRateDuty
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostDuty
               , @Result1 = @LcRcptUnitCostDuty OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            set @DutyExchRate = @LcRcptExchRateDuty

            if @Severity > 0
               goto EOF
         end
     end

     -- Brokerage
     set @LcRcptRowPointerBrokerage = null
     set @LcRcptVendNumBrokerage = null
     select @LcRcptRowPointerBrokerage = RowPointer
     , @LcRcptVendNumBrokerage = vend_num
     , @LcRcptExchRateBrokerage = exch_rate
     , @LcRcptVoucheredBrokerage = vouchered
     from lc_rcpt
     where lc_rcpt.ref_num      = @PoRcptPoNum
     and lc_rcpt.ref_line_suf   = @PoRcptPoLine
     and lc_rcpt.ref_release    = @PoRcptPoRelease
     and lc_rcpt.ref_type       = 'P'
     and lc_rcpt.rcvd_date      = @PoRcptRcvdDate
     and lc_rcpt.date_seq       = @PoRcptDateSeq
     and (lc_rcpt.grn_num = @GrnNumNotNull OR (lc_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
     and lc_rcpt.lc_type = 'B'

     if @LcRcptRowPointerBrokerage is not null
     begin
         if @LcRcptVendNumBrokerage is not null
         begin
            set @LcCurrCodeBrokerage = null
            select @LcCurrCodeBrokerage = curr_code
            from vendor with (readuncommitted)
            where vend_num = @LcRcptVendNumBrokerage

            if @CurrparmsCurrCode != @PoCurrCode
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @PoCurrCode
               , @FromDomestic = 0
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @PoRcptExchRate
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostBrokerage
               , @Result1 = @LcRcptUnitCostBrokerage OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            if @Severity > 0
               goto EOF

            if @CurrparmsCurrCode != @LcCurrCodeBrokerage
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @LcCurrCodeBrokerage
               , @FromDomestic = 1
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @LcRcptExchRateBrokerage
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostBrokerage
               , @Result1 = @LcRcptUnitCostBrokerage OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            set @BrokerageExchRate = @LcRcptExchRateBrokerage

            if @Severity > 0
               goto EOF
         end
     end

     -- Insurance
     set @LcRcptRowPointerInsurance = null
     set @LcRcptVendNumInsurance = null
     select @LcRcptRowPointerInsurance = RowPointer
     , @LcRcptVendNumInsurance = vend_num
     , @LcRcptExchRateInsurance = exch_rate
     , @LcRcptVoucheredInsurance = vouchered
     from lc_rcpt
     where lc_rcpt.ref_num      = @PoRcptPoNum
     and lc_rcpt.ref_line_suf   = @PoRcptPoLine
     and lc_rcpt.ref_release    = @PoRcptPoRelease
     and lc_rcpt.ref_type       = 'P'
     and lc_rcpt.rcvd_date      = @PoRcptRcvdDate
     and lc_rcpt.date_seq       = @PoRcptDateSeq
     and (lc_rcpt.grn_num = @GrnNumNotNull OR (lc_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
     and lc_rcpt.lc_type = 'I'

     if @LcRcptRowPointerInsurance is not null
     begin
         if @LcRcptVendNumInsurance is not null
         begin
            set @LcCurrCodeInsurance = null
            select @LcCurrCodeInsurance = curr_code
            from vendor with (readuncommitted)
            where vend_num = @LcRcptVendNumInsurance

            if @CurrparmsCurrCode != @PoCurrCode
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @PoCurrCode
               , @FromDomestic = 0
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @PoRcptExchRate
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostInsurance
               , @Result1 = @LcRcptUnitCostInsurance OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            if @Severity > 0
               goto EOF

            if @CurrparmsCurrCode != @LcCurrCodeInsurance
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @LcCurrCodeInsurance
               , @FromDomestic = 1
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @LcRcptExchRateInsurance
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostInsurance
               , @Result1 = @LcRcptUnitCostInsurance OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            set @InsuranceExchRate = @LcRcptExchRateInsurance

            if @Severity > 0
               goto EOF
         end
     end

     -- LocFrt
     set @LcRcptRowPointerLocFrt = null
     set @LcRcptVendNumLocFrt = null
     select @LcRcptRowPointerLocFrt = RowPointer
     , @LcRcptVendNumLocFrt = vend_num
     , @LcRcptExchRateLocFrt = exch_rate
     , @LcRcptVoucheredLocFrt = vouchered
     from lc_rcpt
     where lc_rcpt.ref_num      = @PoRcptPoNum
     and lc_rcpt.ref_line_suf   = @PoRcptPoLine
     and lc_rcpt.ref_release    = @PoRcptPoRelease
     and lc_rcpt.ref_type       = 'P'
     and lc_rcpt.rcvd_date      = @PoRcptRcvdDate
     and lc_rcpt.date_seq       = @PoRcptDateSeq
     and (lc_rcpt.grn_num = @GrnNumNotNull OR (lc_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
     and lc_rcpt.lc_type = 'L'

     if @LcRcptRowPointerLocFrt is not null
     begin
         if @LcRcptVendNumLocFrt is not null
         begin
            set @LcCurrCodeLocFrt = null
            select @LcCurrCodeLocFrt = curr_code
            from vendor with (readuncommitted)
            where vend_num = @LcRcptVendNumLocFrt

            if @CurrparmsCurrCode != @PoCurrCode
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @PoCurrCode
               , @FromDomestic = 0
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @PoRcptExchRate
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostLocFrt
               , @Result1 = @LcRcptUnitCostLocFrt OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            if @Severity > 0
               goto EOF

            if @CurrparmsCurrCode != @LcCurrCodeLocFrt
               EXEC @Severity = dbo.CurrCnvtSp
                 @CurrCode = @LcCurrCodeLocFrt
               , @FromDomestic = 1
               , @UseBuyRate = 1
               , @RoundResult = 0
               , @Date = null
               , @TRate = @LcRcptExchRateLocFrt
               , @Infobar = @Infobar output
               , @Amount1 = @LcRcptUnitCostLocFrt
               , @Result1 = @LcRcptUnitCostLocFrt OUTPUT
               , @Site = @ParmsSite
               , @DomCurrCode = @CurrparmsCurrCode

            set @LocFrtExchRate = @LcRcptExchRateLocFrt

            if @Severity > 0
               goto EOF
         end
     end

        if (@Return = 1 and @PoRcptQtyVouchered > 0)
        or (@Return = 0 and @TAdjQty < 0)
        begin
           if @Return = 1 and @PoRcptQtyVouchered > 0
           begin
              if @PoRcptQtyReceived > @TAdjQty AND @PoRcptQtyVouchered > @TAdjQty
                 set @UseQty = @TAdjQty
              else
                 set @UseQty = dbo.MinAmt(@PoRcptQtyVouchered, @PoRcptQtyReceived)

              SET @PoRcptQtyReturned = @PoRcptQtyReturned + @UseQty
              SET @PoRcptQtyReceived = @PoRcptQtyReceived - @UseQty

              if @PoRcptQtyReturned <= @PoRcptQtyVouchered
              BEGIN
                 SET @TAdjQty = @TAdjQty - @UseQty

                 UPDATE po_rcpt
             SET  qty_returned = @PoRcptQtyReturned
                    , qty_received = @PoRcptQtyReceived
                 WHERE rowpointer = @PoRcptRowpointer
              END
           end
           else
              SET @PoRcptQtyReceived = @PoRcptQtyReceived + @TAdjQty

           IF @PoRcptByCons <> 0 AND @PoRcptQtyReceived <= 0
           begin
               select @PoitemRowPointer = RowPointer
               from poitem
               where poitem.po_num = @PoNum
               and poitem.po_line = @PoLine
               and poitem.po_release = @PoRelease

               update @poitems
               set cons_num = cons_num - 1
               where RowPointer = @PoitemRowPointer
            end

           SET @FreightPlaces = NULL
           SET @DutyPlaces = NULL
           SET @BrokeragePlaces = NULL
           SET @InsurancePlaces = NULL
           SET @LocFrtPlaces = NULL
           SELECT @FreightPlaces = max(isnull(currency.places, @PoPlaces))
           FROM lc_rcpt
               left outer join vendor with (readuncommitted) on
                  vendor.vend_num = lc_rcpt.vend_num
               left outer join currency with (readuncommitted) on
                  currency.curr_code = vendor.curr_code
           WHERE lc_rcpt.ref_num      = @PoRcptPoNum
           AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
           AND lc_rcpt.ref_release    = @PoRcptPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.lc_type        = 'F'
           AND lc_rcpt.vouchered      = 0
           AND qty_ordered            >0
           
           SELECT @DutyPlaces = max(isnull(currency.places, @PoPlaces))
           FROM lc_rcpt
               left outer join vendor with (readuncommitted) on
                  vendor.vend_num = lc_rcpt.vend_num
               left outer join currency with (readuncommitted) on
                  currency.curr_code = vendor.curr_code
           WHERE lc_rcpt.ref_num      = @PoRcptPoNum
           AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
           AND lc_rcpt.ref_release    = @PoRcptPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.lc_type        = 'D'
           AND lc_rcpt.vouchered      = 0
           AND qty_ordered            >0
           
           SELECT @BrokeragePlaces = max(isnull(currency.places, @PoPlaces))
           FROM lc_rcpt
               left outer join vendor with (readuncommitted) on
                  vendor.vend_num = lc_rcpt.vend_num
               left outer join currency with (readuncommitted) on
                  currency.curr_code = vendor.curr_code
           WHERE lc_rcpt.ref_num      = @PoRcptPoNum
           AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
           AND lc_rcpt.ref_release    = @PoRcptPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.lc_type        = 'B'
           AND lc_rcpt.vouchered      = 0
           AND qty_ordered            >0
           
           SELECT @InsurancePlaces = max(isnull(currency.places, @PoPlaces))
           FROM lc_rcpt
               left outer join vendor with (readuncommitted) on
                  vendor.vend_num = lc_rcpt.vend_num
               left outer join currency with (readuncommitted) on
                  currency.curr_code = vendor.curr_code
           WHERE lc_rcpt.ref_num      = @PoRcptPoNum
           AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
           AND lc_rcpt.ref_release    = @PoRcptPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.lc_type        = 'I'
           AND lc_rcpt.vouchered      = 0
           AND qty_ordered            >0
           
           SELECT @LocFrtPlaces = max(isnull(currency.places, @PoPlaces))
           FROM lc_rcpt
               left outer join vendor with (readuncommitted) on
                  vendor.vend_num = lc_rcpt.vend_num
               left outer join currency with (readuncommitted) on
                  currency.curr_code = vendor.curr_code
           WHERE lc_rcpt.ref_num      = @PoRcptPoNum
           AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
           AND lc_rcpt.ref_release    = @PoRcptPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.lc_type        = 'L'
           AND lc_rcpt.vouchered      = 0
           AND qty_ordered            >0
                 
           IF @Return = 0 and @TAdjQty < 0
           BEGIN
              IF EXISTS(SELECT 1 FROM lc_rcpt
                        WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                        AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                        AND lc_rcpt.ref_release    = @PoRcptPoRelease
                        AND lc_rcpt.ref_type       = 'P'
                        AND lc_rcpt.lc_type        = 'F'
                        AND lc_rcpt.vouchered      = 0
                        AND qty_ordered            >0)
              BEGIN
                 SELECT @LcRcptTotalDomAmount = SUM(round(unit_cost * qty_received, isnull(currency.places, @PoPlaces)))
                      , @LcRcptTotalForAmount = SUM(rcvd_amt)
                      , @LcRcptTotalQty = SUM(qty_received)
                      , @UseRateIsDivisor = max(rate_is_divisor)
                 FROM lc_rcpt
                  left outer join vendor with (readuncommitted) on
                     vendor.vend_num = lc_rcpt.vend_num
                  left outer join currency with (readuncommitted) on
                     currency.curr_code = vendor.curr_code
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'F'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 SET @LcRcptAverage = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 SET @LcRcptAverageConv = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 IF @UseRateIsDivisor = 0
                    SET @LcRcptExchRateCal = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalDomAmount <> 0 THEN @LcRcptTotalDomAmount ELSE 1 END
                 ELSE
                    SET @LcRcptExchRateCal = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalForAmount <> 0 THEN @LcRcptTotalForAmount ELSE 1 END

                 UPDATE lc_rcpt
                 SET
                   lc_rcpt.unit_cost = @LcRcptAverage
                 , lc_rcpt.rcvd_amt  = round(@LcRcptAverageConv * qty_received, @FreightPlaces)
                 , exch_rate         = @LcRcptExchRateCal
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'F'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 IF @CurrparmsCurrCode != @PoCurrCode
                    EXEC @Severity = dbo.CurrCnvtSp
                      @CurrCode = @PoCurrCode
                    , @FromDomestic = 1
                    , @UseBuyRate = 1
                    , @RoundResult = 0
                    , @Date = null
                    , @TRate = @PoRcptExchRate
                 , @Infobar = @Infobar output
                    , @Amount1 = @LcRcptAverage
                    , @Result1 = @Freight OUTPUT
                    , @Site = @ParmsSite
                    , @DomCurrCode = @CurrparmsCurrCode
                 ELSE
                    SET @Freight = @LcRcptAverage

                 SET @LcRcptUnitCostFreight = @LcRcptAverageConv
              END

              IF EXISTS(SELECT 1 FROM lc_rcpt
                        WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                        AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                        AND lc_rcpt.ref_release    = @PoRcptPoRelease
                        AND lc_rcpt.ref_type       = 'P'
                        AND lc_rcpt.lc_type        = 'D'
                        AND lc_rcpt.vouchered      = 0
                        AND qty_ordered            >0)
              BEGIN
                 SELECT @LcRcptTotalDomAmount = SUM(round(unit_cost * qty_received, isnull(currency.places, @PoPlaces)))
                      , @LcRcptTotalForAmount = SUM(rcvd_amt)
                      , @LcRcptTotalQty = SUM(qty_received)
                      , @UseRateIsDivisor = max(rate_is_divisor)
                 FROM lc_rcpt
                  left outer join vendor with (readuncommitted) on
                     vendor.vend_num = lc_rcpt.vend_num
                  left outer join currency with (readuncommitted) on
                     currency.curr_code = vendor.curr_code
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'D'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 SET @LcRcptAverage = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 SET @LcRcptAverageConv = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 IF @UseRateIsDivisor = 0
                    SET @LcRcptExchRateCal = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalDomAmount <> 0 THEN @LcRcptTotalDomAmount ELSE 1 END
                 ELSE
                    SET @LcRcptExchRateCal = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalForAmount <> 0 THEN @LcRcptTotalForAmount ELSE 1 END

                 UPDATE lc_rcpt
                 SET
                   lc_rcpt.unit_cost = @LcRcptAverage
                 , lc_rcpt.rcvd_amt  = round(@LcRcptAverageConv * qty_received, @DutyPlaces)
                 , exch_rate         = @LcRcptExchRateCal
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'D'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 IF @CurrparmsCurrCode != @PoCurrCode
                    EXEC @Severity = dbo.CurrCnvtSp
                      @CurrCode = @PoCurrCode
                    , @FromDomestic = 1
                    , @UseBuyRate = 1
                    , @RoundResult = 0
                    , @Date = null
                    , @TRate = @PoRcptExchRate
                    , @Infobar = @Infobar output
                    , @Amount1 = @LcRcptAverage
                    , @Result1 = @Duty OUTPUT
                    , @Site = @ParmsSite
                    , @DomCurrCode = @CurrparmsCurrCode
                 ELSE
                    SET @Duty = @LcRcptAverage

                 SET @LcRcptUnitCostDuty = @LcRcptAverageConv
              END

           IF EXISTS(SELECT 1 FROM lc_rcpt
                        WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                        AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                        AND lc_rcpt.ref_release    = @PoRcptPoRelease
                        AND lc_rcpt.ref_type       = 'P'
                        AND lc_rcpt.lc_type        = 'B'
                        AND lc_rcpt.vouchered      = 0
                        AND qty_ordered            >0)
              BEGIN
                 SELECT @LcRcptTotalDomAmount = SUM(round(unit_cost * qty_received, isnull(currency.places, @PoPlaces)))
                      , @LcRcptTotalForAmount = SUM(rcvd_amt)
                      , @LcRcptTotalQty = SUM(qty_received)
                      , @UseRateIsDivisor = max(rate_is_divisor)
                 FROM lc_rcpt
                  left outer join vendor with (readuncommitted) on
                     vendor.vend_num = lc_rcpt.vend_num
                  left outer join currency with (readuncommitted) on
                     currency.curr_code = vendor.curr_code
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'B'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 SET @LcRcptAverage = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 SET @LcRcptAverageConv = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 IF @UseRateIsDivisor = 0
                    SET @LcRcptExchRateCal = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalDomAmount <> 0 THEN @LcRcptTotalDomAmount ELSE 1 END
                 ELSE
                    SET @LcRcptExchRateCal = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalForAmount <> 0 THEN @LcRcptTotalForAmount ELSE 1 END

                 UPDATE lc_rcpt
                 SET
                   lc_rcpt.unit_cost = @LcRcptAverage
                 , lc_rcpt.rcvd_amt  = round(@LcRcptAverageConv * qty_received, @BrokeragePlaces)
                 , exch_rate         = @LcRcptExchRateCal
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'B'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 IF @CurrparmsCurrCode != @PoCurrCode
                    EXEC @Severity = dbo.CurrCnvtSp
                      @CurrCode = @PoCurrCode
                    , @FromDomestic = 1
                    , @UseBuyRate = 1
                    , @RoundResult = 0
                    , @Date = null
                    , @TRate = @PoRcptExchRate
                    , @Infobar = @Infobar output
                    , @Amount1 = @LcRcptAverage
                    , @Result1 = @Brokerage OUTPUT
                    , @Site = @ParmsSite
                    , @DomCurrCode = @CurrparmsCurrCode
                 ELSE
                    SET @Brokerage = @LcRcptAverage

                 SET @LcRcptUnitCostBrokerage = @LcRcptAverageConv
              END

              IF EXISTS(SELECT 1 FROM lc_rcpt
                        WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                        AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                        AND lc_rcpt.ref_release    = @PoRcptPoRelease
                        AND lc_rcpt.ref_type       = 'P'
                        AND lc_rcpt.lc_type        = 'I'
                        AND lc_rcpt.vouchered      = 0
                        AND qty_ordered            >0)
              BEGIN
                 SELECT @LcRcptTotalDomAmount = SUM(round(unit_cost * qty_received, isnull(currency.places, @PoPlaces)))
                      , @LcRcptTotalForAmount = SUM(rcvd_amt)
                      , @LcRcptTotalQty = SUM(qty_received)
                      , @UseRateIsDivisor = max(rate_is_divisor)
                 FROM lc_rcpt
                  left outer join vendor with (readuncommitted) on
                     vendor.vend_num = lc_rcpt.vend_num
                  left outer join currency with (readuncommitted) on
                     currency.curr_code = vendor.curr_code
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'I'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 SET @LcRcptAverage = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 SET @LcRcptAverageConv = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 IF @UseRateIsDivisor = 0
                    SET @LcRcptExchRateCal = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalDomAmount <> 0 THEN @LcRcptTotalDomAmount ELSE 1 END
                 ELSE
                    SET @LcRcptExchRateCal = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalForAmount <> 0 THEN @LcRcptTotalForAmount ELSE 1 END

                 UPDATE lc_rcpt
                 SET
                   lc_rcpt.unit_cost = @LcRcptAverage
                 , lc_rcpt.rcvd_amt  = round(@LcRcptAverageConv * qty_received, @InsurancePlaces)
                 , exch_rate         = @LcRcptExchRateCal
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'I'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 IF @CurrparmsCurrCode != @PoCurrCode
                    EXEC @Severity = dbo.CurrCnvtSp
                      @CurrCode = @PoCurrCode
                    , @FromDomestic = 1
                    , @UseBuyRate = 1
                    , @RoundResult = 0
                    , @Date = null
                    , @TRate = @PoRcptExchRate
                    , @Infobar = @Infobar output
                    , @Amount1 = @LcRcptAverage
                    , @Result1 = @Insurance OUTPUT
                    , @Site = @ParmsSite
                    , @DomCurrCode = @CurrparmsCurrCode
                 ELSE
                    SET @Insurance = @LcRcptAverage

                 SET @LcRcptUnitCostInsurance = @LcRcptAverageConv
              END

              IF EXISTS(SELECT 1 FROM lc_rcpt
                        WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                        AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                        AND lc_rcpt.ref_release    = @PoRcptPoRelease
                        AND lc_rcpt.ref_type       = 'P'
                        AND lc_rcpt.lc_type        = 'L'
                        AND lc_rcpt.vouchered      = 0
                        AND qty_ordered            >0)
              BEGIN
                 SELECT @LcRcptTotalDomAmount = SUM(round(unit_cost * qty_received, isnull(currency.places, @PoPlaces)))
                      , @LcRcptTotalForAmount = SUM(rcvd_amt)
                      , @LcRcptTotalQty = SUM(qty_received)
                      , @UseRateIsDivisor = max(rate_is_divisor)
                 FROM lc_rcpt
                  left outer join vendor with (readuncommitted) on
                     vendor.vend_num = lc_rcpt.vend_num
                  left outer join currency with (readuncommitted) on
                     currency.curr_code = vendor.curr_code
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'L'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 SET @LcRcptAverage = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 SET @LcRcptAverageConv = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalQty <> 0 THEN @LcRcptTotalQty ELSE 1 END
                 IF @UseRateIsDivisor = 0
                    SET @LcRcptExchRateCal = @LcRcptTotalForAmount / CASE WHEN @LcRcptTotalDomAmount <> 0 THEN @LcRcptTotalDomAmount ELSE 1 END
                 ELSE
                    SET @LcRcptExchRateCal = @LcRcptTotalDomAmount / CASE WHEN @LcRcptTotalForAmount <> 0 THEN @LcRcptTotalForAmount ELSE 1 END

                 UPDATE lc_rcpt
                 SET
                   lc_rcpt.unit_cost = @LcRcptAverage
                 , lc_rcpt.rcvd_amt  = round(@LcRcptAverageConv * qty_received, @LocFrtPlaces)
                 , exch_rate         = @LcRcptExchRateCal
                 WHERE lc_rcpt.ref_num      = @PoRcptPoNum
                 AND lc_rcpt.ref_line_suf   = @PoRcptPoLine
                 AND lc_rcpt.ref_release    = @PoRcptPoRelease
                 AND lc_rcpt.ref_type       = 'P'
                 AND lc_rcpt.lc_type        = 'L'
                 AND lc_rcpt.vouchered      = 0
                 AND qty_ordered            >0

                 IF @CurrparmsCurrCode != @PoCurrCode
                    EXEC @Severity = dbo.CurrCnvtSp
                      @CurrCode = @PoCurrCode
                    , @FromDomestic = 1
                    , @UseBuyRate = 1
                    , @RoundResult = 0
                    , @Date = null
                    , @TRate = @PoRcptExchRate
                    , @Infobar = @Infobar output
                    , @Amount1 = @LcRcptAverage
                    , @Result1 = @LocFrt OUTPUT
                    , @Site = @ParmsSite
                    , @DomCurrCode = @CurrparmsCurrCode
                 ELSE
                    SET @LocFrt = @LcRcptAverage

                 SET @LcRcptUnitCostLocFrt = @LcRcptAverageConv
              END
           END

           if @Return = 0 and @TAdjQty < 0
           begin
              SET @TAdjQty = 0

              IF @PoRcptQtyReceived + @PoRcptQtyReturned < @PoRcptQtyVouchered
              BEGIN
                 SET @TAdjQty            = @PoRcptQtyReceived + @PoRcptQtyReturned - @PoRcptQtyVouchered
                 SET @PoRcptQtyReceived  = @PoRcptQtyVouchered - @PoRcptQtyReturned
              END

              UPDATE po_rcpt
              SET qty_received = @PoRcptQtyReceived
              WHERE rowpointer = @PoRcptRowpointer
           end

            IF @PoRcptQtyReceived + @PoRcptQtyReturned = 0
            BEGIN
               DELETE po_rcpt
               WHERE po_rcpt.rowpointer = @PoRcptRowpointer

               SET @PoRcptRowpointer = NULL
            END

           IF @PoRcptQtyReceived <= 0
              DELETE lc_rcpt
              WHERE RowPointer in (@LcRcptRowPointerFreight, @LcRcptRowPointerDuty, @LcRcptRowPointerBrokerage, @LcRcptRowPointerInsurance, @LcRcptRowPointerLocFrt)
              and lc_rcpt.vouchered = 0
           ELSE
            UPDATE lc_rcpt
            SET
              lc_rcpt.qty_received = @PoRcptQtyReceived
            , lc_rcpt.rcvd_amt = round(@PoRcptQtyReceived * case
               when lc_type = 'F' then @LcRcptUnitCostFreight
               when lc_type = 'D' then @LcRcptUnitCostDuty
               when lc_type = 'B' then @LcRcptUnitCostBrokerage
               when lc_type = 'I' then @LcRcptUnitCostInsurance
               when lc_type = 'L' then @LcRcptUnitCostLocFrt
               end
               , case
               when lc_type = 'F' then @FreightPlaces
               when lc_type = 'D' then @DutyPlaces
               when lc_type = 'B' then @BrokeragePlaces
               when lc_type = 'I' then @InsurancePlaces
               when lc_type = 'L' then @LocFrtPlaces
               end)
            WHERE RowPointer in (@LcRcptRowPointerFreight, @LcRcptRowPointerDuty, @LcRcptRowPointerBrokerage, @LcRcptRowPointerInsurance, @LcRcptRowPointerLocFrt)
            and lc_rcpt.vouchered = 0

         declare @LastLcRcptDateSeq1 DateSeqType
         , @LcRcptQty QtyUnitType

         if @Return = 1 and @PoRcptQtyVouchered > 0
            set @LcRcptQty = - @QtyToReceive
         else
            set @LcRcptQty = @QtyToReceive

         if @LcRcptVoucheredFreight = 1
         and @LcRcptUnitCostFreight != 0
         begin
            SET @LastLcRcptDateSeq1 = 0

            SELECT top 1 @LastLcRcptDateSeq1 = lc_rcpt.date_seq
            FROM lc_rcpt
            WHERE lc_rcpt.ref_num      = @PoNum
            AND lc_rcpt.ref_line_suf   = @PoLine
            AND lc_rcpt.ref_release    = @PoRelease
            AND lc_rcpt.ref_type       = 'P'
            AND lc_rcpt.rcvd_date      = @TransDate
            AND lc_rcpt.lc_type        = 'F'
            order by date_seq desc

            if @LcCurrCodeFreight = @CurrparmsCurrCode
               set @UsePlaces = @DomCurrPlaces
            else if @LcCurrCodeFreight = @PoCurrCode
               set @UsePlaces = @PoPlaces
            else
               select @UsePlaces = places
               from currency with (readuncommitted)
               where curr_code = @LcCurrCodeFreight

            INSERT INTO lc_rcpt (ref_num, ref_line_suf, ref_release, rcvd_date, date_seq, grn_num
            , lc_type
            , qty_ordered
            , qty_received
            , unit_cost
            , rcvd_amt
            , vch_amt, vouchered, voucher
            , vend_num
            , ref_type
            , exch_rate
            )
            VALUES (@PoNum, @PoLine, @PoRelease, @TransDate, @LastLcRcptDateSeq1 + 1, @GrnNum
            , 'F'
            , @LcRcptQty
            , @LcRcptQty
            , @LcRcptUnitCostFreight
            , round(@LcRcptQty * @LcRcptUnitCostFreight, @UsePlaces)
            , 0, 0, 0
            , @LcRcptVendNumFreight
            , 'P'
            , @LcRcptExchRateFreight
            )
         end

         if @LcRcptVoucheredDuty = 1
         and @LcRcptUnitCostDuty != 0
         begin
            SET @LastLcRcptDateSeq1 = 0

            SELECT top 1 @LastLcRcptDateSeq1 = lc_rcpt.date_seq
            FROM lc_rcpt
            WHERE lc_rcpt.ref_num      = @PoNum
            AND lc_rcpt.ref_line_suf   = @PoLine
            AND lc_rcpt.ref_release    = @PoRelease
            AND lc_rcpt.ref_type       = 'P'
            AND lc_rcpt.rcvd_date      = @TransDate
            AND lc_rcpt.lc_type        = 'D'
            order by date_seq desc

            if @LcCurrCodeDuty = @CurrparmsCurrCode
               set @UsePlaces = @DomCurrPlaces
            else if @LcCurrCodeDuty = @PoCurrCode
               set @UsePlaces = @PoPlaces
            else
               select @UsePlaces = places
               from currency with (readuncommitted)
               where curr_code = @LcCurrCodeDuty

            INSERT INTO lc_rcpt (ref_num, ref_line_suf, ref_release, rcvd_date, date_seq, grn_num
            , lc_type
            , qty_ordered
       , qty_received
            , unit_cost
            , rcvd_amt
            , vch_amt, vouchered, voucher
            , vend_num
            , ref_type
            , exch_rate
            )
            VALUES (@PoNum, @PoLine, @PoRelease, @TransDate, @LastLcRcptDateSeq1 + 1, @GrnNum
            , 'D'
            , @LcRcptQty
            , @LcRcptQty
            , @LcRcptUnitCostDuty
            , round(@LcRcptQty * @LcRcptUnitCostDuty, @UsePlaces)
            , 0, 0, 0
            , @LcRcptVendNumDuty
            , 'P'
            , @LcRcptExchRateDuty
            )
         end

         if @LcRcptVoucheredBrokerage = 1
         and @LcRcptUnitCostBrokerage != 0
         begin
            SET @LastLcRcptDateSeq1 = 0

            SELECT top 1 @LastLcRcptDateSeq1 = lc_rcpt.date_seq
            FROM lc_rcpt
            WHERE lc_rcpt.ref_num      = @PoNum
            AND lc_rcpt.ref_line_suf   = @PoLine
            AND lc_rcpt.ref_release    = @PoRelease
            AND lc_rcpt.ref_type       = 'P'
            AND lc_rcpt.rcvd_date      = @TransDate
            AND lc_rcpt.lc_type        = 'B'
            order by date_seq desc

            if @LcCurrCodeBrokerage = @CurrparmsCurrCode
               set @UsePlaces = @DomCurrPlaces
            else if @LcCurrCodeBrokerage = @PoCurrCode
               set @UsePlaces = @PoPlaces
            else
               select @UsePlaces = places
               from currency with (readuncommitted)
               where curr_code = @LcCurrCodeBrokerage

            INSERT INTO lc_rcpt (ref_num, ref_line_suf, ref_release, rcvd_date, date_seq, grn_num
            , lc_type
            , qty_ordered
            , qty_received
            , unit_cost
            , rcvd_amt
            , vch_amt, vouchered, voucher
            , vend_num
            , ref_type
            , exch_rate
            )
            VALUES (@PoNum, @PoLine, @PoRelease, @TransDate, @LastLcRcptDateSeq1 + 1, @GrnNum
            , 'B'
            , @LcRcptQty
            , @LcRcptQty
            , @LcRcptUnitCostBrokerage
            , round(@LcRcptQty * @LcRcptUnitCostBrokerage, @UsePlaces)
            , 0, 0, 0
            , @LcRcptVendNumBrokerage
            , 'P'
            , @LcRcptExchRateBrokerage
            )
         end

         if @LcRcptVoucheredInsurance = 1
         and @LcRcptUnitCostInsurance != 0
         begin
            SET @LastLcRcptDateSeq1 = 0

            SELECT top 1 @LastLcRcptDateSeq1 = lc_rcpt.date_seq
            FROM lc_rcpt
            WHERE lc_rcpt.ref_num      = @PoNum
            AND lc_rcpt.ref_line_suf   = @PoLine
            AND lc_rcpt.ref_release    = @PoRelease
            AND lc_rcpt.ref_type       = 'P'
            AND lc_rcpt.rcvd_date      = @TransDate
            AND lc_rcpt.lc_type        = 'I'
            order by date_seq desc

            if @LcCurrCodeInsurance = @CurrparmsCurrCode
               set @UsePlaces = @DomCurrPlaces
            else if @LcCurrCodeInsurance = @PoCurrCode
               set @UsePlaces = @PoPlaces
            else
               select @UsePlaces = places
               from currency with (readuncommitted)
               where curr_code = @LcCurrCodeInsurance

            INSERT INTO lc_rcpt (ref_num, ref_line_suf, ref_release, rcvd_date, date_seq, grn_num
            , lc_type
            , qty_ordered
            , qty_received
            , unit_cost
            , rcvd_amt
            , vch_amt, vouchered, voucher
            , vend_num
            , ref_type
            , exch_rate
            )
            VALUES (@PoNum, @PoLine, @PoRelease, @TransDate, @LastLcRcptDateSeq1 + 1, @GrnNum
            , 'I'
            , @LcRcptQty
            , @LcRcptQty
            , @LcRcptUnitCostInsurance
            , round(@LcRcptQty * @LcRcptUnitCostInsurance, @UsePlaces)
            , 0, 0, 0
            , @LcRcptVendNumInsurance
     , 'P'
            , @LcRcptExchRateInsurance
            )
         end

         if @LcRcptVoucheredLocFrt = 1
         and @LcRcptUnitCostLocFrt != 0
         begin
            SET @LastLcRcptDateSeq1 = 0

            SELECT top 1 @LastLcRcptDateSeq1 = lc_rcpt.date_seq
            FROM lc_rcpt
            WHERE lc_rcpt.ref_num      = @PoNum
            AND lc_rcpt.ref_line_suf   = @PoLine
            AND lc_rcpt.ref_release    = @PoRelease
            AND lc_rcpt.ref_type       = 'P'
            AND lc_rcpt.rcvd_date      = @TransDate
            AND lc_rcpt.lc_type        = 'L'
            order by date_seq desc

            if @LcCurrCodeLocFrt = @CurrparmsCurrCode
               set @UsePlaces = @DomCurrPlaces
            else if @LcCurrCodeLocFrt = @PoCurrCode
               set @UsePlaces = @PoPlaces
            else
               select @UsePlaces = places
               from currency with (readuncommitted)
               where curr_code = @LcCurrCodeLocFrt

            INSERT INTO lc_rcpt (ref_num, ref_line_suf, ref_release, rcvd_date, date_seq, grn_num
            , lc_type
            , qty_ordered
            , qty_received
            , unit_cost
            , rcvd_amt
            , vch_amt, vouchered, voucher
            , vend_num
            , ref_type
            , exch_rate
            )
            VALUES (@PoNum, @PoLine, @PoRelease, @TransDate, @LastLcRcptDateSeq1 + 1, @GrnNum
            , 'L'
            , @LcRcptQty
            , @LcRcptQty
            , @LcRcptUnitCostLocFrt
            , round(@LcRcptQty * @LcRcptUnitCostLocFrt, @UsePlaces)
            , 0, 0, 0
            , @LcRcptVendNumLocFrt
            , 'P'
            , @LcRcptExchRateLocFrt
            )
         end

         IF (@Return = 1 and @PoRcptQtyVouchered > @PoRcptQtyReturned and @PoRcptQtyReceived > 0)
         or (@Return = 0 and @TAdjQty = 0)
            BREAK
        end

     IF (@ItemRowPointer IS NOT NULL) and @ItemCostMethod = 'F'
        IF (@PoRcptRowpointer IS NOT NULL)
        BEGIN
           IF @TranDateRecordFind = 1
           BEGIN
              SELECT TOP 1
                   @PoRcptRowpointer     = po_rcpt.rowpointer
                 , @PoRcptItemCost       = po_rcpt.item_cost
                 , @PoRcptQtyReturned    = po_rcpt.qty_returned
                 , @PoRcptQtyReceived    = po_rcpt.qty_received
                 , @PoRcptByCons         = po_rcpt.by_cons
                 , @PoRcptPoNum          = po_rcpt.po_num
                 , @PoRcptPoLine         = po_rcpt.po_line
                 , @PoRcptPoRelease      = po_rcpt.po_release
                 , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                 , @PoRcptDateSeq        = po_rcpt.date_seq
                 , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
              FROM po_rcpt
              WHERE
                 (  po_rcpt.po_num          = @PoNum
                    AND po_rcpt.po_line     = @PoLine
                    AND po_rcpt.po_release  = @PoRelease
                    AND (po_rcpt.grn_num    = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                    AND po_rcpt.grn_line    = @GrnLine
                 )
                 AND
                 (  (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  = @PoRcptPoRelease
                       AND po_rcpt.rcvd_date   = @PoRcptRcvdDate
                       AND po_rcpt.date_seq    > @PoRcptDateSeq
                    )
                    OR
                    (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  = @PoRcptPoRelease
                       AND po_rcpt.rcvd_date   > @PoRcptRcvdDate
                    )
                    OR
                    (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  > @PoRcptPoRelease
                    )
                    OR
                    (  po_rcpt.po_num       = @PoRcptPoNum
                       AND po_rcpt.po_line  > @PoRcptPoLine
                    )
                    OR
                       po_rcpt.po_num > @PoRcptPoNum
                 )
              AND CAST(po_rcpt.rcvd_date AS DATE) = @TransDateDateOnly
              ORDER BY
              po_rcpt.grn_num -- force NULL to the top
                 , po_rcpt.po_num
                 , po_rcpt.po_line
                 , po_rcpt.po_release
                 , po_rcpt.rcvd_date
                 , po_rcpt.date_seq

              IF @@rowcount <> 1
                 SET @PoRcptRowpointer = NULL
              ELSE
                 SET @TranDateRecordFind = 1

              IF @PoRcptRowpointer IS NULL
              BEGIN
                 SELECT TOP 1
                      @PoRcptRowpointer     = po_rcpt.rowpointer
                    , @PoRcptItemCost       = po_rcpt.item_cost
                    , @PoRcptQtyReturned    = po_rcpt.qty_returned
                    , @PoRcptQtyReceived    = po_rcpt.qty_received
                    , @PoRcptByCons         = po_rcpt.by_cons
                    , @PoRcptPoNum          = po_rcpt.po_num
                    , @PoRcptPoLine         = po_rcpt.po_line
                    , @PoRcptPoRelease      = po_rcpt.po_release
                    , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                    , @PoRcptDateSeq        = po_rcpt.date_seq
                    , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
                 FROM po_rcpt
                 WHERE
                    (  po_rcpt.po_num          = @PoNum
                       AND po_rcpt.po_line     = @PoLine
                       AND po_rcpt.po_release  = @PoRelease
                       AND (po_rcpt.grn_num    = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                       AND po_rcpt.grn_line    = @GrnLine
                    )
                    AND
                    (  (  po_rcpt.po_num          = @PoRcptPoNum
                          AND po_rcpt.po_line     = @PoRcptPoLine
                          AND po_rcpt.po_release  = @PoRcptPoRelease
                          AND po_rcpt.rcvd_date   = @PoRcptRcvdDate
                          AND po_rcpt.date_seq    > @PoRcptDateSeq
                       )
                       OR
                       (  po_rcpt.po_num          = @PoRcptPoNum
                          AND po_rcpt.po_line     = @PoRcptPoLine
                          AND po_rcpt.po_release  = @PoRcptPoRelease
                          AND po_rcpt.rcvd_date   > @PoRcptRcvdDate
                       )
                       OR
                       (  po_rcpt.po_num          = @PoRcptPoNum
                          AND po_rcpt.po_line     = @PoRcptPoLine
                          AND po_rcpt.po_release  > @PoRcptPoRelease
                       )
                       OR
                       (  po_rcpt.po_num       = @PoRcptPoNum
                          AND po_rcpt.po_line  > @PoRcptPoLine
                       )
                       OR
                          po_rcpt.po_num > @PoRcptPoNum
                    )
                 AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
                 ORDER BY
                 po_rcpt.grn_num -- force NULL to the top
                    , po_rcpt.po_num
                    , po_rcpt.po_line
                    , po_rcpt.po_release
                    , po_rcpt.rcvd_date
                    , po_rcpt.date_seq
		         
                 IF @@rowcount <> 1
                    SET @PoRcptRowpointer = NULL
              END        
           END
           ELSE
           BEGIN
 SELECT TOP 1
                   @PoRcptRowpointer     = po_rcpt.rowpointer
                 , @PoRcptItemCost       = po_rcpt.item_cost
                 , @PoRcptQtyReturned    = po_rcpt.qty_returned
                 , @PoRcptQtyReceived    = po_rcpt.qty_received
                 , @PoRcptByCons         = po_rcpt.by_cons
                 , @PoRcptPoNum          = po_rcpt.po_num
                 , @PoRcptPoLine         = po_rcpt.po_line
                 , @PoRcptPoRelease      = po_rcpt.po_release
                 , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                 , @PoRcptDateSeq        = po_rcpt.date_seq
                 , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
              FROM po_rcpt
              WHERE
                 (  po_rcpt.po_num          = @PoNum
                    AND po_rcpt.po_line     = @PoLine
                    AND po_rcpt.po_release  = @PoRelease
                    AND (po_rcpt.grn_num    = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                    AND po_rcpt.grn_line    = @GrnLine
                 )
                 AND
                 (  (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  = @PoRcptPoRelease
                       AND po_rcpt.rcvd_date   = @PoRcptRcvdDate
                       AND po_rcpt.date_seq    > @PoRcptDateSeq
                    )
                    OR
                    (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  = @PoRcptPoRelease
                       AND po_rcpt.rcvd_date   > @PoRcptRcvdDate
                    )
                    OR
                    (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  > @PoRcptPoRelease
                    )
                    OR
                    (  po_rcpt.po_num       = @PoRcptPoNum
                       AND po_rcpt.po_line  > @PoRcptPoLine
                    )
                    OR
                       po_rcpt.po_num > @PoRcptPoNum
                 )
              AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
              ORDER BY
              po_rcpt.grn_num -- force NULL to the top
                 , po_rcpt.po_num
                 , po_rcpt.po_line
                 , po_rcpt.po_release
                 , po_rcpt.rcvd_date
                 , po_rcpt.date_seq
		      
              IF @@rowcount <> 1
                 SET @PoRcptRowpointer = NULL
           END
        END
        ELSE
        BEGIN
           IF @TranDateRecordFind = 1
           BEGIN
              SELECT TOP 1
                   @PoRcptRowpointer     = po_rcpt.rowpointer
                 , @PoRcptItemCost       = po_rcpt.item_cost
                 , @PoRcptQtyReturned    = po_rcpt.qty_returned
                 , @PoRcptQtyReceived    = po_rcpt.qty_received
                 , @PoRcptByCons         = po_rcpt.by_cons
                 , @PoRcptPoNum          = po_rcpt.po_num
                 , @PoRcptPoLine         = po_rcpt.po_line
                 , @PoRcptPoRelease      = po_rcpt.po_release
                 , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                 , @PoRcptDateSeq        = po_rcpt.date_seq
                 , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
              FROM po_rcpt
              WHERE
                 po_rcpt.po_num          = @PoNum
                 AND po_rcpt.po_line     = @PoLine
                 AND po_rcpt.po_release  = @PoRelease
                 AND(po_rcpt.grn_num     = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                 AND po_rcpt.grn_line = @GrnLine
              AND CAST(po_rcpt.rcvd_date AS DATE) = @TransDateDateOnly
     ORDER BY
              po_rcpt.grn_num -- force NULL to the top
                 , po_rcpt.po_num
                 , po_rcpt.po_line
                 , po_rcpt.po_release
                 , po_rcpt.rcvd_date
                 , po_rcpt.date_seq

              IF @@rowcount <> 1
                 SET @PoRcptRowpointer = NULL
              ELSE
                 SET @TranDateRecordFind = 1
		      
              IF @PoRcptRowpointer IS NULL
              BEGIN
                 SELECT TOP 1
                      @PoRcptRowpointer     = po_rcpt.rowpointer
                    , @PoRcptItemCost       = po_rcpt.item_cost
                    , @PoRcptQtyReturned    = po_rcpt.qty_returned
                    , @PoRcptQtyReceived    = po_rcpt.qty_received
                    , @PoRcptByCons         = po_rcpt.by_cons
                    , @PoRcptPoNum          = po_rcpt.po_num
                    , @PoRcptPoLine         = po_rcpt.po_line
                    , @PoRcptPoRelease      = po_rcpt.po_release
                    , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                    , @PoRcptDateSeq        = po_rcpt.date_seq
                    , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
                 FROM po_rcpt
                 WHERE
                    po_rcpt.po_num          = @PoNum
                    AND po_rcpt.po_line     = @PoLine
                    AND po_rcpt.po_release  = @PoRelease
                    AND(po_rcpt.grn_num     = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                    AND po_rcpt.grn_line = @GrnLine
                 AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
                 ORDER BY
                 po_rcpt.grn_num -- force NULL to the top
                    , po_rcpt.po_num
                    , po_rcpt.po_line
                    , po_rcpt.po_release
                    , po_rcpt.rcvd_date
                    , po_rcpt.date_seq
		         
                 IF @@rowcount <> 1
                    SET @PoRcptRowpointer = NULL
              END
           END
           ELSE
           BEGIN
              SELECT TOP 1
                   @PoRcptRowpointer     = po_rcpt.rowpointer
                 , @PoRcptItemCost       = po_rcpt.item_cost
                 , @PoRcptQtyReturned    = po_rcpt.qty_returned
                 , @PoRcptQtyReceived    = po_rcpt.qty_received
                 , @PoRcptByCons         = po_rcpt.by_cons
                 , @PoRcptPoNum          = po_rcpt.po_num
                 , @PoRcptPoLine         = po_rcpt.po_line
                 , @PoRcptPoRelease      = po_rcpt.po_release
                 , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                 , @PoRcptDateSeq        = po_rcpt.date_seq
                 , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
              FROM po_rcpt
              WHERE
                 po_rcpt.po_num          = @PoNum
                 AND po_rcpt.po_line     = @PoLine
                 AND po_rcpt.po_release  = @PoRelease
                 AND(po_rcpt.grn_num     = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                 AND po_rcpt.grn_line = @GrnLine
              AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
              ORDER BY
              po_rcpt.grn_num -- force NULL to the top
                 , po_rcpt.po_num
                 , po_rcpt.po_line
                 , po_rcpt.po_release
                 , po_rcpt.rcvd_date
                 , po_rcpt.date_seq
		      
              IF @@rowcount <> 1
                 SET @PoRcptRowpointer = NULL
           END
        END
     ELSE
        IF (@PoRcptRowpointer IS NOT NULL)
        BEGIN
           IF @TranDateRecordFind = 1
           BEGIN
              SELECT TOP 1
                   @PoRcptRowpointer     = po_rcpt.rowpointer
                 , @PoRcptItemCost       = po_rcpt.item_cost
                 , @PoRcptQtyReturned    = po_rcpt.qty_returned
                 , @PoRcptQtyReceived    = po_rcpt.qty_received
                 , @PoRcptByCons         = po_rcpt.by_cons
                 , @PoRcptPoNum          = po_rcpt.po_num
                 , @PoRcptPoLine         = po_rcpt.po_line
                 , @PoRcptPoRelease      = po_rcpt.po_release
                 , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                 , @PoRcptDateSeq        = po_rcpt.date_seq
                 , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
              FROM po_rcpt
              WHERE
                 (  po_rcpt.po_num          = @PoNum
                    AND po_rcpt.po_line     = @PoLine
                    AND po_rcpt.po_release  = @PoRelease
                    AND (po_rcpt.grn_num    = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull=''))
                    AND po_rcpt.grn_line    = @GrnLine
                 )
                 AND
                 (  (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  = @PoRcptPoRelease
                       AND po_rcpt.rcvd_date   = @PoRcptRcvdDate
                       AND po_rcpt.date_seq    < @PoRcptDateSeq
                    )
                    OR
                    (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  = @PoRcptPoRelease
                       AND po_rcpt.rcvd_date   < @PoRcptRcvdDate
                    )
                    OR
                    (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  < @PoRcptPoRelease
                    )
                    OR
                    (  po_rcpt.po_num       = @PoRcptPoNum
                       AND po_rcpt.po_line  < @PoRcptPoLine
                    )
                    OR
                       po_rcpt.po_num < @PoRcptPoNum
                 )
              AND CAST(po_rcpt.rcvd_date AS DATE) = @TransDateDateOnly
              ORDER BY
              po_rcpt.grn_num asc -- force NULL to the top
                 , po_rcpt.po_num     DESC
                 , po_rcpt.po_line    DESC
                 , po_rcpt.po_release DESC
                 , po_rcpt.rcvd_date  DESC
                 , po_rcpt.date_seq   DESC

              IF @@rowcount <> 1
                 SET @PoRcptRowpointer = NULL
              ELSE
                 SET @TranDateRecordFind = 1		      

              IF @PoRcptRowpointer IS NULL
              BEGIN
                 SELECT TOP 1
                      @PoRcptRowpointer     = po_rcpt.rowpointer
                    , @PoRcptItemCost       = po_rcpt.item_cost
                    , @PoRcptQtyReturned    = po_rcpt.qty_returned
                    , @PoRcptQtyReceived    = po_rcpt.qty_received
                    , @PoRcptByCons         = po_rcpt.by_cons
                    , @PoRcptPoNum          = po_rcpt.po_num
                    , @PoRcptPoLine         = po_rcpt.po_line
                    , @PoRcptPoRelease      = po_rcpt.po_release
                    , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                    , @PoRcptDateSeq        = po_rcpt.date_seq
                    , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
                 FROM po_rcpt
                 WHERE
                    (  po_rcpt.po_num          = @PoNum
                       AND po_rcpt.po_line     = @PoLine
                       AND po_rcpt.po_release  = @PoRelease
                       AND (po_rcpt.grn_num    = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull=''))
                       AND po_rcpt.grn_line    = @GrnLine
                    )
                    AND
                    (  (  po_rcpt.po_num          = @PoRcptPoNum
                     AND po_rcpt.po_line     = @PoRcptPoLine
                          AND po_rcpt.po_release  = @PoRcptPoRelease
                          AND po_rcpt.rcvd_date   = @PoRcptRcvdDate
                          AND po_rcpt.date_seq    < @PoRcptDateSeq
                       )
                       OR
                       (  po_rcpt.po_num          = @PoRcptPoNum
                          AND po_rcpt.po_line     = @PoRcptPoLine
                          AND po_rcpt.po_release  = @PoRcptPoRelease
                          AND po_rcpt.rcvd_date   < @PoRcptRcvdDate
                       )
                       OR
                       (  po_rcpt.po_num          = @PoRcptPoNum
                          AND po_rcpt.po_line     = @PoRcptPoLine
                          AND po_rcpt.po_release  < @PoRcptPoRelease
                       )
                       OR
                       (  po_rcpt.po_num       = @PoRcptPoNum
                          AND po_rcpt.po_line  < @PoRcptPoLine
                       )
                       OR
                          po_rcpt.po_num < @PoRcptPoNum
                    )
                 AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
                 ORDER BY
                 po_rcpt.grn_num asc -- force NULL to the top
                    , po_rcpt.po_num     DESC
                    , po_rcpt.po_line    DESC
                    , po_rcpt.po_release DESC
                    , po_rcpt.rcvd_date  DESC
                    , po_rcpt.date_seq   DESC
		         
                 IF @@rowcount <> 1
                    SET @PoRcptRowpointer = NULL
              END
           END
           ELSE
           BEGIN
              SELECT TOP 1
                   @PoRcptRowpointer     = po_rcpt.rowpointer
                 , @PoRcptItemCost       = po_rcpt.item_cost
                 , @PoRcptQtyReturned    = po_rcpt.qty_returned
                 , @PoRcptQtyReceived    = po_rcpt.qty_received
                 , @PoRcptByCons         = po_rcpt.by_cons
                 , @PoRcptPoNum          = po_rcpt.po_num
                 , @PoRcptPoLine         = po_rcpt.po_line
                 , @PoRcptPoRelease      = po_rcpt.po_release
                 , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                 , @PoRcptDateSeq        = po_rcpt.date_seq
                 , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
              FROM po_rcpt
              WHERE
                 (  po_rcpt.po_num          = @PoNum
                    AND po_rcpt.po_line     = @PoLine
                    AND po_rcpt.po_release  = @PoRelease
                    AND (po_rcpt.grn_num    = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull=''))
                    AND po_rcpt.grn_line    = @GrnLine
                 )
                 AND
                 (  (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  = @PoRcptPoRelease
                       AND po_rcpt.rcvd_date   = @PoRcptRcvdDate
                       AND po_rcpt.date_seq    < @PoRcptDateSeq
                    )
                    OR
                    (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  = @PoRcptPoRelease
                       AND po_rcpt.rcvd_date   < @PoRcptRcvdDate
                    )
                    OR
                    (  po_rcpt.po_num          = @PoRcptPoNum
                       AND po_rcpt.po_line     = @PoRcptPoLine
                       AND po_rcpt.po_release  < @PoRcptPoRelease
                    )
                    OR
                    (  po_rcpt.po_num       = @PoRcptPoNum
                       AND po_rcpt.po_line  < @PoRcptPoLine
                    )
                    OR
                       po_rcpt.po_num < @PoRcptPoNum
                 )
              AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
              ORDER BY
              po_rcpt.grn_num asc -- force NULL to the top
                 , po_rcpt.po_num     DESC
                 , po_rcpt.po_line    DESC
                 , po_rcpt.po_release DESC
                 , po_rcpt.rcvd_date  DESC
                 , po_rcpt.date_seq   DESC
		      
              IF @@rowcount <> 1
                 SET @PoRcptRowpointer = NULL
           END
        END
        ELSE
        BEGIN
           IF @TranDateRecordFind = 1
           BEGIN
              SELECT TOP 1
                   @PoRcptRowpointer     = po_rcpt.rowpointer
                 , @PoRcptItemCost       = po_rcpt.item_cost
                 , @PoRcptQtyReturned    = po_rcpt.qty_returned
                 , @PoRcptQtyReceived    = po_rcpt.qty_received
                 , @PoRcptByCons         = po_rcpt.by_cons
                 , @PoRcptPoNum          = po_rcpt.po_num
                 , @PoRcptPoLine         = po_rcpt.po_line
                 , @PoRcptPoRelease      = po_rcpt.po_release
                 , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                 , @PoRcptDateSeq        = po_rcpt.date_seq
                 , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
              FROM po_rcpt
              WHERE
                 po_rcpt.po_num          = @PoNum
                 AND po_rcpt.po_line     = @PoLine
                 AND po_rcpt.po_release  = @PoRelease
                 AND(po_rcpt.grn_num     = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                 AND po_rcpt.grn_line    = @GrnLine
                 AND CAST(po_rcpt.rcvd_date AS DATE) = @TransDateDateOnly
              ORDER BY
              po_rcpt.grn_num asc -- force NULL to the top
                 , po_rcpt.po_num     DESC
                 , po_rcpt.po_line    DESC
                 , po_rcpt.po_release DESC
                 , po_rcpt.rcvd_date  DESC
                 , po_rcpt.date_seq   DESC

              IF @@rowcount <> 1
                 SET @PoRcptRowpointer = NULL
              ELSE
                 SET @TranDateRecordFind = 1		      

              IF @PoRcptRowpointer IS NULL
              BEGIN
                 SELECT TOP 1
                      @PoRcptRowpointer     = po_rcpt.rowpointer
                    , @PoRcptItemCost       = po_rcpt.item_cost
                    , @PoRcptQtyReturned    = po_rcpt.qty_returned
                    , @PoRcptQtyReceived    = po_rcpt.qty_received
                    , @PoRcptByCons         = po_rcpt.by_cons
                    , @PoRcptPoNum          = po_rcpt.po_num
                    , @PoRcptPoLine         = po_rcpt.po_line
                    , @PoRcptPoRelease      = po_rcpt.po_release
                    , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                    , @PoRcptDateSeq        = po_rcpt.date_seq
                    , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
                 FROM po_rcpt
                 WHERE
                    po_rcpt.po_num          = @PoNum
                    AND po_rcpt.po_line     = @PoLine
                    AND po_rcpt.po_release  = @PoRelease
                    AND(po_rcpt.grn_num     = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                    AND po_rcpt.grn_line    = @GrnLine
                    AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
                 ORDER BY
                 po_rcpt.grn_num asc -- force NULL to the top
                    , po_rcpt.po_num     DESC
                    , po_rcpt.po_line    DESC
                    , po_rcpt.po_release DESC
                    , po_rcpt.rcvd_date  DESC
                    , po_rcpt.date_seq   DESC
		         
                 IF @@rowcount <> 1
                    SET @PoRcptRowpointer = NULL
              END
           END
   ELSE
           BEGIN
              SELECT TOP 1
                   @PoRcptRowpointer     = po_rcpt.rowpointer
                 , @PoRcptItemCost       = po_rcpt.item_cost
                 , @PoRcptQtyReturned    = po_rcpt.qty_returned
                 , @PoRcptQtyReceived    = po_rcpt.qty_received
                 , @PoRcptByCons         = po_rcpt.by_cons
                 , @PoRcptPoNum          = po_rcpt.po_num
                 , @PoRcptPoLine         = po_rcpt.po_line
                 , @PoRcptPoRelease      = po_rcpt.po_release
                 , @PoRcptRcvdDate       = po_rcpt.rcvd_date
                 , @PoRcptDateSeq        = po_rcpt.date_seq
                 , @PoRcptQtyVouchered   = po_rcpt.qty_vouchered
              FROM po_rcpt
              WHERE
                 po_rcpt.po_num          = @PoNum
                 AND po_rcpt.po_line     = @PoLine
                 AND po_rcpt.po_release  = @PoRelease
                 AND(po_rcpt.grn_num     = @GrnNumNotNull OR (po_rcpt.grn_num IS NULL AND @GrnNumNotNull =''))
                 AND po_rcpt.grn_line    = @GrnLine
                 AND CAST(po_rcpt.rcvd_date AS DATE) <> @TransDateDateOnly
              ORDER BY
              po_rcpt.grn_num asc -- force NULL to the top
                 , po_rcpt.po_num     DESC
                 , po_rcpt.po_line    DESC
                 , po_rcpt.po_release DESC
                 , po_rcpt.rcvd_date  DESC
                 , po_rcpt.date_seq   DESC
		      
              IF @@rowcount <> 1
                 SET @PoRcptRowpointer = NULL
           END
        END
  END
END
else
   set @PoapItemCost = @Material

DECLARE
  @GrnLineRowPointer   RowPointer

IF @GrnNum IS NOT NULL
BEGIN
   select top 1 @PoitemUM = poitem.u_m
   from poitem with (readuncommitted)
   where poitem.po_num = @PoNum
   and poitem.po_line = @PoLine

  /*Check GRN already exist */
  IF EXISTS ( SELECT grn_num
  FROM grn_hdr
  WHERE vend_num = @VendNum AND
  grn_num = @GrnNum )
     SET @GRNExists =1

  /* Create GRN */
  IF @GRNExists = 0
  BEGIN
     INSERT INTO grn_hdr  (    vend_num
                             , grn_num
                             , grn_hdr_date
                             , stat
                             , whse
                             , ship_code
                          )
     VALUES   (    @VendNum
                 , @GrnNum
                 , @TransDate
                 , 'I'
                 , @Whse
                 , @ShipCode
              )

     SET @GrnLineRowPointer = NEWID()

     INSERT INTO grn_line (    vend_num
                             , grn_num
                             , grn_line
                             , po_num
                             , po_line
                             , po_release
                             , qty_rec
                             , qty_rej
                             , RowPointer
                             , u_m
                          )
     VALUES   (    @VendNum
                 , @GrnNum
                 , 1
                 , @PoNum
                 , @PoLine
                 , @PoRelease
                 , @QtyToReceive
                 , @QtyToReject
                 , @GrnLineRowPointer
                 , @PoitemUM
              )

     SET @GRNExists = 1
     SET @GrnLine   = 1

     DECLARE
        @NewGrnLine ListYesNoType

     SET @NewGrnLine = 1
  END
  ELSE
  IF @GrnLine = 0
  BEGIN
     /* GRN exists, but line doesn't */

     SET @GrnLineRowPointer = NEWID()

     DECLARE
        @LastGrnLine   GrnLineType

     SET @LastGrnLine = 0

     SELECT TOP 1
        @LastGrnLine = grn_line.grn_line
     FROM grn_line
     WHERE
        grn_line.vend_num    = @VendNum
        AND grn_line.grn_num = @GrnNum
     ORDER BY
        grn_line.grn_line DESC

     SET @GrnLine = @LastGrnLine + 1

     INSERT INTO grn_line (    vend_num
                      , grn_num
                             , grn_line
                             , po_num
                             , po_line
                             , po_release
                             , qty_rec
                             , qty_rej
                             , RowPointer
                             , u_m
                          )
     VALUES   (    @VendNum
                 , @GrnNum
                 , @GrnLine
                 , @PoNum
                 , @PoLine
                 , @PoRelease
                 , @QtyToReceive
                 , @QtyToReject
                 , @GrnLineRowPointer
                 , @PoitemUM
              )

     SET @NewGrnLine = 1
   END
   ELSE
   BEGIN
      /* update GRN existing line */

      UPDATE grn_line
      SET
        /* We might need to update the record again later */
          @GrnLineRowPointer = grn_line.RowPointer
        , grn_line.qty_rec   = grn_line.qty_rec + Case  When @Return<>0 Then -@QtyToReceive Else @QtyToReceive End
        , grn_line.qty_rej   = grn_line.qty_rej + @QtyToReject
      FROM grn_line
      WHERE
        grn_line.vend_num       = @VendNum
        AND grn_line.grn_num    = @GrnNum
        AND grn_line.grn_line   = @GrnLine
   END
END

DECLARE
    @ReleaseQty              QtyUnitType
  , @AlreadyVisitedPoRelease PoReleaseType
  , @ThisPoRelease           PoReleaseType
  , @PoitemWhse              WhseType
  , @PoitemQtyOrdered        QtyUnitType
  , @PoitemQtyReceived       QtyUnitType
  , @PoitemUnitMatCost       CostPrcType
  , @PoitemEcCode            EcCodeType
  , @PoitemExportValue       AmountType
  , @PoitemUnitWeight        UnitWeightType
  , @PoitemTransNat          TransNatType
  , @PoitemTransNat2         TransNat2Type
  , @PoitemCommCode          CommodityCodeType
  , @PoitemSupplQtyConvFactor UMConvFactorType
  , @PoitemProcessInd        ProcessIndType
  , @PoitemDelterm           DeltermType
  , @PoitemOrigin            EcCodeType
  , @PoitemTransport         TransportType
  , @PoitemNonInvAcct        AcctType
  , @PoitemNonInvAcctUnit1   UnitCode1Type
  , @PoitemNonInvAcctUnit2   UnitCode2Type
  , @PoitemNonInvAcctUnit3   UnitCode3Type
  , @PoitemNonInvAcctUnit4   UnitCode4Type
  , @TId                     JournalIdType
  , @PoItemRevision          RevisionType

SET @ReleaseQty              = @QtyToReceive
SET @AlreadyVisitedPoRelease = 0
SET @TId                     = 'PO Dist'

-- BLANKET-LOOP
WHILE @ReleaseQty <> 0
BEGIN
  IF @PoType = 'B' AND @PoRelease = 0
  BEGIN
     SET @PoitemRowPointer   = NULL
     SET @ThisPoRelease      = 0

     /* find next release item to distribute to.
      * we only will distribute as much as was ordered on a release item.
      * if we have received more than was ordered on a release item, then
      * distribute enough to fill the current release item and distribute
      * the remainder over subsequent release items.
      * if this happens to be the last release item, then distribute
      * the remaining portion even though we may overfill the order.
     */

      SELECT
          @PoitemRowPointer        = poitem.RowPointer
        , @ThisPoRelease           = poitem.po_release
        , @PoitemQtyOrdered        = poitem.qty_ordered
        , @PoitemQtyReceived       = poitem.qty_received
        , @PoitemUnitMatCost       = poitem.unit_mat_cost
        , @PoitemExportValue       = poitem.export_value
        , @PoitemUnitWeight        = poitem.unit_weight
      FROM @poitems as poitem
      WHERE poitem.po_release > @AlreadyVisitedPoRelease
      AND (poitem.qty_ordered - poitem.qty_received)  > 0

     IF @PoitemRowPointer IS NULL
     BEGIN
        SELECT TOP 1
             @PoitemRowPointer        = poitem.RowPointer
           , @ThisPoRelease           = poitem.po_release
           , @PoitemQtyOrdered        = poitem.qty_ordered
           , @PoitemQtyReceived       = poitem.qty_received
           , @PoitemUnitMatCost       = poitem.unit_mat_cost
           , @PoitemExportValue       = poitem.export_value
           , @PoitemUnitWeight        = poitem.unit_weight
        FROM @poitems as poitem
        ORDER BY poitem.po_release DESC

        SET @QtyToReceive = @ReleaseQty
     END
     ELSE
        SET @QtyToReceive =  CASE
                                WHEN NOT EXISTS ( SELECT *
                                                  FROM @poitems as poitem
                                                  WHERE (poitem.qty_ordered - poitem.qty_received)  > 0
                                                     AND poitem.po_release > @ThisPoRelease)
                                   THEN
                                      @ReleaseQty
                                ELSE
                                   dbo.MinQtySp(@PoitemQtyOrdered - @PoitemQtyReceived, @ReleaseQty)
                             END

     SET @ReleaseQty = @ReleaseQty - @QtyToReceive

     -- Q=IsCompareWillSet3NoYes ... Just do it!
  END
  ELSE
     SELECT
          @PoitemRowPointer        = poitem.RowPointer
        , @ThisPoRelease           = poitem.po_release
        , @PoitemQtyOrdered        = poitem.qty_ordered
        , @PoitemQtyReceived       = poitem.qty_received
        , @PoitemUnitMatCost       = poitem.unit_mat_cost
        , @PoitemExportValue       = poitem.export_value
        , @PoitemUnitWeight        = poitem.unit_weight
     FROM @poitems as poitem
     WHERE poitem.po_release = @PoRelease

  IF @PoitemRowPointer IS NULL
  BEGIN
     EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                , 'E=NoExist3'
                                , '@poitem'
                                , '@poitem.po_num'
                                , @PoNum
                                , '@poitem.po_line'
                                , @PoLine
                                , '@poitem.po_release'
                                , @PoRelease

     GOTO EOF
  END

   SELECT
     @Item                    = poitem.item
   , @PoitemWhse              = poitem.whse
   , @PoitemUM                = poitem.u_m
   , @PoitemEcCode            = poitem.ec_code
   , @PoitemTransNat          = poitem.trans_nat
   , @PoitemTransNat2         = poitem.trans_nat_2
   , @PoitemCommCode          = poitem.comm_code
   , @PoitemSupplQtyConvFactor = poitem.suppl_qty_conv_factor
   , @PoitemProcessInd        = poitem.process_ind
   , @PoitemDelterm           = poitem.delterm
   , @PoitemOrigin            = poitem.origin
   , @PoitemTransport         = poitem.transport
   , @PoitemNonInvAcct        = poitem.non_inv_acct
   , @PoitemNonInvAcctUnit1   = poitem.non_inv_acct_unit1
   , @PoitemNonInvAcctUnit2   = poitem.non_inv_acct_unit2
   , @PoitemNonInvAcctUnit3   = poitem.non_inv_acct_unit3
   , @PoitemNonInvAcctUnit4   = poitem.non_inv_acct_unit4
   , @PoitemPreassignLots     = poitem.preassign_lots
   , @PoitemPreassignSerials  = poitem.preassign_serials
   , @PoItemRevision           = poitem.revision
   , @PoitemExportValue       = poitem.export_value
   FROM poitem
   WHERE poitem.po_num = @PoNum
   AND poitem.po_line = @PoLine
   AND poitem.po_release = @ThisPoRelease

  SET @PoitemUnitMatCost = @PoitemUnitMatCost - @TaxAmount
  If @GRNExists = 1
  BEGIN
   IF @Whse IS NOT NULL AND @PoitemWhse IS NOT NULL and @Whse <> @PoitemWhse
   BEGIN
      SET @PoitemWhse_Orig = @PoitemWhse
      SET @PoitemWhse = @Whse
      SET @GRNFlag      = 1
   END
  END


  -- Simulate Progress's "FIND NEXT" on next iteration:
  SET @AlreadyVisitedPoRelease = @ThisPoRelease
  SET @PoitemUMNotNull = ISNULL(@PoitemUM,'')

  IF @NewGrnLine <> 0
     UPDATE grn_line
     SET u_m = @PoitemUM
     WHERE grn_line.RowPointer = @GrnLineRowPointer
        AND (u_m <> @PoitemUM OR (u_m IS NULL AND @PoitemUMNotNull <> ''))

  DECLARE
     @ConvFactor UMConvFactorType

  EXEC dbo.GetUmCfSp      @PoitemUM
                    , @Item
                    , @VendNum
                    , 'P'
                    , @ConvFactor     OUTPUT
                    , @Infobar -- Ignore error
                     , @Site = @ParmsSite

  /* @PoitemEcCode will have the ssd ec code if we're in such a country. */
  IF @ParmsEcReporting <> 0 AND
     @PoitemEcCode IS NOT NULL AND
     ISNULL(@PoitemProcessInd,'') <> '3' /* Process Ind of 3 indicates service. do not create ssd record in this case.  */
  BEGIN
     DECLARE
        @RcptCost   CostPrcType

     SET @RcptCost = @Cost

     /* Formerly po/po-t-ssd.p: */

     DECLARE
          @Qty            QtyUnitType
        , @TForValue      AmountType
        , @TRate          ExchRateType
        , @TCase          LongListType
        , @TExportValue   AmountType
        , @TTransInd      TransIndicatorType
        , @TTransNat      TransNatType
        , @TTransNat2     TransNat2Type
        , @CError         FlagNyType
        , @NewTransNum    MatlTransNumType

     SET @Qty          = @QtyToReceive
     SET @TForValue    = 0
     SET @TRate        = 0
     SET @TExportValue = 0
     SET @CError       = 0
     SET @NewTransNum  = 0

     SELECT
          @TaxparmsTwoExchRates = taxparms.two_exch_rates
        , @TaxparmsRowpointer   = taxparms.rowpointer
     FROM taxparms with (readuncommitted)

     SELECT
          @ReasonTransIndicator = reason.trans_indicator
        , @ReasonTransNat = reason.trans_nat
        , @ReasonTransNat2 = reason.trans_nat_2
        , @ReasonRowpointer = reason.rowpointer
     FROM reason with (readuncommitted)
     WHERE reason.reason_class     = 'PO RETURN'
        AND reason.reason_code  = @ReasonCode

     SELECT
          @CommodityRowpointer  = commodity.rowpointer
        , @CommoditySupplQtyReq = commodity.suppl_qty_req
        , @CommodityCommCode    = commodity.comm_code
     FROM commodity with (readuncommitted)
     WHERE commodity.comm_code = @PoitemCommCode

     IF (@CommodityRowpointer IS NOT NULL)
           AND @CommoditySupplQtyReq <> 0
           AND (@PoitemSupplQtyConvFactor IS NULL OR @PoitemSupplQtyConvFactor <= 0)
     BEGIN
        EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                   , 'I=IsCompare1'
                                   , '@commodity.suppl_qty_req'
                                   , @CommoditySupplQtyReq
                                   , '@commodity'
                                   , '@commodity.comm_code'
                                   , @CommodityCommCode

        EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                   , 'E=MustCompare>'
                                   , '@poitem.suppl_qty_conv_factor'
                                   , '0'

        GOTO EOF
     END

     IF @Return <> 0 AND @Qty < 0
     BEGIN
        /* Negative Debit Return to correct data entry */
        /* A reason code is not prompted for in this case so we assume Arrival */
        SET @TCase        = 'Adjustment'
        SET @Qty          = - @Qty
        SET @TExportValue = @PoitemExportValue
        SET @TTransInd    = 'A'
        SET @TTransNat    = @PoitemTransNat
        SET @TTransNat2   = @PoitemTransNat2
     END
     ELSE
        IF @Return = 0 AND @Qty >= 0
        BEGIN
           /* Regular Receipt */
           SET @TCase        = 'Regular' /* new po_rcpt */
           SET @TExportValue = @PoitemExportValue
           SET @TTransInd    = 'A'
           SET @TTransNat    = @PoitemTransNat
           SET @TTransNat2   = @PoitemTransNat2
        END
        ELSE
           IF @Return = 0 AND @Qty < 0 AND @ReasonTransIndicator = 'A'
           BEGIN
              /* Negative Receipt to correct data entry */
              SET @TCase        = 'Adjustment' /* adjust existing po_rcpt */
              SET @TExportValue = @PoitemExportValue
              SET @TTransInd    = @ReasonTransIndicator
              SET @TTransNat    = @ReasonTransNat
              SET @TTransNat2   = @ReasonTransNat2
           END
           ELSE
              IF @Return = 0 AND @Qty < 0 AND @ReasonTransIndicator = 'D'
              BEGIN
                 /* Negative Receipt for returned part */
                 SET @TCase        = 'Adjustment'
                 SET @Qty          = - @Qty
                 SET @TExportValue = @PoitemExportValue
                 SET @RcptCost     = @RcptCost
                 SET @TTransInd    = @ReasonTransIndicator
                 SET @TTransNat    = @ReasonTransNat
                 SET @TTransNat2   = @ReasonTransNat2
              END
              ELSE
                 IF @Return <> 0 AND @Qty >= 0 AND @ReasonTransIndicator = 'A'
                 BEGIN
                    /* Debit Return to correct data entry */
                    SET @TCase        = 'Adjustment'
                    SET @Qty          = - @Qty
                    SET @TExportValue = - @PoitemExportValue
                    SET @RcptCost     = - @RcptCost
                    SET @TTransInd    = @ReasonTransIndicator
                    SET @TTransNat    = @ReasonTransNat
                    SET @TTransNat2   = @ReasonTransNat2
                 END
                 ELSE
                    IF @Return <> 0 AND @Qty >= 0 AND @ReasonTransIndicator = 'D'
                    BEGIN
                       /* Debit Return for returned part */
                       SET @TCase        = 'Adjustment'
                       SET @TExportValue = @PoitemExportValue
                       SET @TTransInd    = @ReasonTransIndicator
                       SET @TTransNat    = @ReasonTransNat
                       SET @TTransNat2   = @ReasonTransNat2
                    END

     DECLARE
        @RateTable  NVARCHAR(8)

     SET @RateTable =  CASE
                          WHEN @TaxparmsTwoExchRates <> 0
                             THEN
                                'curr_uk'
                          ELSE
                             'currate'
                       END

     SET @TRate =   CASE
                       WHEN @FixedRate <> 0
                          THEN
                             @PoExchRate
                       ELSE
                          NULL
                    END
     IF ISNULL(@RcptCost,0) = 0
     BEGIN
        SET @TExportValue = ISNULL(@PoitemExportValue,0)
        SET @TransExportValuetoDom = 1
     END
     ELSE
     BEGIN
       SET @TForValue = @RcptCost
       SET @TransExportValuetoDom = 0
     END
     if @PoCurrCode = @CurrparmsCurrCode
     BEGIN
       IF @TransExportValuetoDom = 0
         set @TExportValue = @TForValue
       ELSE
         SET @TForValue = @TExportValue
      END
      else
      BEGIN
         IF @TransExportValuetoDom = 0
            EXEC @Severity = dbo.CurrCnvtSingleValueSp
              @CurrCode = @PoCurrCode
            , @FromDomestic = 0
            , @UseBuyRate = 1
            , @RoundResult = 0
            , @RateDate = @TransDate
            , @BRateTable = @RateTable
            , @TRate = @TRate           OUTPUT
            , @Infobar = @Infobar       OUTPUT
            , @Amount = @TForValue
            , @Result = @TExportValue   OUTPUT
            , @Site = @ParmsSite
         ELSE
            EXEC @Severity = dbo.CurrCnvtSingleValueSp
              @CurrCode = @PoCurrCode
            , @FromDomestic = 1
            , @UseBuyRate = 1
            , @RoundResult = 0
            , @RateDate = @TransDate
            , @BRateTable = @RateTable
            , @TRate = @TRate           OUTPUT
            , @Infobar = @Infobar       OUTPUT
            , @Amount = @TExportValue
            , @Result = @TForValue   OUTPUT
            , @Site = @ParmsSite
    END
     IF @Severity <> 0
        GOTO EOF

     SET @SsdRowpointer = newid()

     IF @TCase = 'Regular'
     BEGIN
        /* Regular SSD Transaction */
        SELECT TOP 1
             @PoRcptRowpointer     = po_rcpt.rowpointer
           , @PoRcptDateSeq        = po_rcpt.date_seq
        FROM po_rcpt
        WHERE
           po_rcpt.po_num = @PoNum
           AND po_rcpt.po_line = @PoLine
           AND po_rcpt.po_release = @PoRelease
           AND po_rcpt.rcvd_date = @TransDate
        ORDER BY
             po_rcpt.po_num DESC
           , po_rcpt.po_line DESC
           , po_rcpt.po_release DESC
           , po_rcpt.rcvd_date DESC
           , po_rcpt.date_seq DESC

        IF @@rowcount <> 1
           SET @PoRcptRowpointer = NULL

        SET @SsdDateSeq         =  CASE
                                      WHEN (@PoRcptRowpointer IS NOT NULL)
                                         THEN
                                            @PoRcptDateSeq + 1
                                      ELSE
                                         1
                                   END
     END
     ELSE
        IF @TCase = 'Adjustment'
        BEGIN
           /* Adjustment to existing SSD transaction */
           /* We'll just throw the whole adjustment against the first po_rcpt
            * we find...
           */
           SELECT TOP 1
                @PoRcptRowpointer     = po_rcpt.rowpointer
              , @PoRcptDateSeq        = po_rcpt.date_seq
           FROM po_rcpt
           WHERE
              po_rcpt.po_num          = @PoNum
              AND po_rcpt.po_line     = @PoLine
              AND po_rcpt.po_release  = @PoRelease
           ORDER BY
                po_rcpt.po_num
              , po_rcpt.po_line
              , po_rcpt.po_release
              , po_rcpt.rcvd_date
              , po_rcpt.date_seq

           IF @@rowcount <> 1
              SET @PoRcptRowpointer = NULL

           SET @SsdDateSeq         =  CASE
                                         WHEN (@PoRcptRowpointer IS NOT NULL)
                                            THEN
                                               @PoRcptDateSeq
                                         ELSE
                                            1
                                      END
        END
   SET @SsdTransDate       = @TransDate
   SET @SsdTransIndicator  = @TTransInd
   SET @SsdRefType         = 'P' /* purchase order */
   SET @SsdRefNum          = @PoNum
   SET @SsdRefLineSuf      = @PoLine
   SET @SsdRefRelease      = @PoRelease
   SET @SsdTransQty        = @Qty
   SET @SsdUnitWeight      = @PoitemUnitWeight * @Qty
   SET @SsdCurrCode        = @PoCurrCode
   SET @SsdForeignValue    = ROUND(@TForValue * @Qty, @PoPlaces)
   SET @SsdExchRate        = @TRate
   SET @SsdExportValue     = ROUND(@TExportValue * @Qty, @DomCurrPlaces)
   SET @SsdCommCode        = @PoitemCommCode
   SET @SsdTransNat        = @TTransNat
   SET @SsdTransNat2       = @TTransNat2
   SET @SsdProcessInd      = @PoitemProcessInd
   SET @SsdDelterm         = @PoitemDelterm
   SET @SsdOrigin          = @PoitemOrigin
   SET @SsdEcCode          = @PoitemEcCode
   SET @SsdTransport       = @PoitemTransport
   SET @SsdPrinted         = 0
   SET @SsdTaxDistrict     = NULL
   SET @SsdPortOfEntry     = NULL
   SET @SsdStatValue       = 0
   SET @SsdVendNum         = @VendNum
   SET @SsdSupplQty        = CASE WHEN @CommoditySupplQtyReq = 1
                                 THEN (@Qty * @PoitemUnitWeight * @ParmsEcConvFactor * @PoitemSupplQtyConvFactor)
                              ELSE 0
                         END

   SET @SsdRefLineSuf = dbo.ExpandKyByType ('InvNumType',@SsdRefLineSuf)

   SET @EcCode = ISNULL(@EcCode,@SsdEcCode)

     INSERT INTO ssd   (    rowpointer
                          , trans_date
                          , trans_indicator
                          , ref_type
                          , ref_num
                          , ref_line_suf
                          , ref_release
                          , date_seq
                          , trans_qty
                          , unit_weight
                          , curr_code
                          , foreign_value
                          , exch_rate
                          , export_value
                          , suppl_qty
                          , comm_code
                          , trans_nat
                          , trans_nat_2
                          , process_ind
                          , delterm
                          , origin
                          , ec_code
                          , transport
                          , printed
                          , tax_district
                          , port_of_entry
                          , stat_value
                          , vend_num
                       )
     VALUES   (    @SsdRowpointer
                 , @SsdTransDate
                 , @SsdTransIndicator
                 , @SsdRefType
                 , @SsdRefNum
                 , @SsdRefLineSuf
                 , @SsdRefRelease
                 , @SsdDateSeq
                 , @SsdTransQty
                 , @SsdUnitWeight
                 , @SsdCurrCode
                 , @SsdForeignValue
                 , @SsdExchRate
                 , @SsdExportValue
                 , @SsdSupplQty
                 , @SsdCommCode
                 , @SsdTransNat
                 , @SsdTransNat2
                 , @SsdProcessInd
                 , @SsdDelterm
                 , @SsdOrigin
                 , @EcCode
                 , @SsdTransport
                 , @SsdPrinted
                 , @SsdTaxDistrict
                 , @SsdPortOfEntry
                 , @SsdStatValue
                 , @SsdVendNum
              )

  END

  IF @ItemContent <> 0 AND @Return = 0
  BEGIN
     EXEC @Severity = dbo.GetItemSurchargeSp
          @Item              = @PItemItem
        , @RefType         = 'P'
        , @RefNum          = @PoNum
        , @RefLine         = @PoLine
        , @RefRelease      = @PoRelease
        , @InvNum          = NULL
        , @TransDate       = @TransDate
        , @RefItemContent  = NULL
        , @SumSurcharge    = @Surcharge OUTPUT

     IF @Severity <> 0
        GOTO EOF
  END

  IF @QtyToReceive > 0 AND @Return = 0
  BEGIN
     /* Create New PO Rcpt record */

     DECLARE
        @LastPoRcptDateSeq   DateSeqType

     SET @LastPoRcptDateSeq = 0

     SELECT top 1
        @LastPoRcptDateSeq = po_rcpt.date_seq
     FROM po_rcpt
     WHERE
        po_rcpt.po_num          = @PoNum
        AND po_rcpt.po_line     = @PoLine
        AND po_rcpt.po_release  = @ThisPoRelease
        AND po_rcpt.rcvd_date   = @TransDate
      order by date_seq desc

     /* store accumulated amounts */
     INSERT INTO po_rcpt  (    po_num
                             , po_line
                             , po_release
                             , grn_num
                             , grn_line
                             , vend_num
                             , pack_num
                             , rcvd_date
                             , date_seq
                             , qty_received
                             , item_cost
                             , unit_mat_cost
                             , unit_duty_cost
                             , unit_freight_cost
                             , unit_brokerage_cost
                             , unit_insurance_cost
                             , unit_loc_frt_cost
                             , by_cons
                             , exch_rate
                             , unit_weight
                             , TH_vend_inv_num
                             , surcharge
                          )
     VALUES   (    @PoNum
                 , @PoLine
                 , @ThisPoRelease
                 , @GrnNum
                 , @GrnLine
                 , @VendNum
                 , @PackNum
                 , @TransDate
                 , @LastPoRcptDateSeq + 1
                 , @QtyToReceive
                 , @Cost
                 , @Material
                 , @Duty
                 , @Freight
                 , @Brokerage
                 , @Insurance
                 , @LocFrt
                 , @Consign
                 , @ExchRate
                 , isnull(@PoitemUnitWeight, @ItemUnitWeight)
                 , @VendInvNum
                 , ISNULL(@Surcharge, 0)
              )

     IF @Consign <> 0 OR (@ItemRowPointer IS NOT NULL)
      begin
         update @poitems
         set cons_num = cons_num + CASE WHEN @Consign <> 0 THEN 1 ELSE 0 END
         , unit_weight = isnull(unit_weight, @ItemUnitWeight)
         where RowPointer = @PoitemRowPointer
      end

     IF (@Duty <> 0 OR @Freight <> 0 OR @Brokerage <> 0 OR @Insurance <> 0 OR @LocFrt <> 0) AND @GrnNum IS NOT NULL
        SELECT
             @DutyVendNum       = grn_hdr.duty_vend_num
           , @FreightVendNum    = grn_hdr.freight_vend_num
           , @BrokerageVendNum  = grn_hdr.brokerage_vend_num
           , @InsuranceVendNum  = grn_hdr.ins_vend_num
           , @LocFrtVendNum     = grn_hdr.loc_frt_vend_num
        FROM grn_hdr
        WHERE grn_hdr.vend_num = @VendNum
           AND grn_hdr.grn_num = @GrnNum

     /* Create a Landed Cost receipt record for EACH landed cost type */
     /* Record is only created when the Landed Cost is NON-zero */

     DECLARE
        @LastLcRcptDateSeq   DateSeqType


     DECLARE

        @DomFreightCost   AmountType
        ,@DomDutyCost      AmountType
        ,@DomBrokerageCost AmountType
        ,@DomInsuranceCost AmountType
        ,@DomLocFrtCost      AmountType
        ,@LUnitFreightCost      CostPrcType
        ,@LUnitDutyCost      CostPrcType
        ,@LUnitBrokerageCost   CostPrcType
        ,@LUnitInsuranceCost   CostPrcType
        ,@LUnitLocFrtCost      CostPrcType
   ,@PoVendNum              VendNumType
   ,@UnitDutyCost              CostPrcType
   ,@UnitFreightCost           CostPrcType
   ,@UnitBrokerageCost         CostPrcType
   ,@UnitInsuranceCost         CostPrcType
   ,@UnitLocFrtCost            CostPrcType
   ,@UnitDutyCostConv          CostPrcType
   ,@UnitFreightCostConv       CostPrcType
   ,@UnitBrokerageCostConv     CostPrcType
   ,@UnitInsuranceCostConv     CostPrcType
   ,@UnitLocFrtCostConv        CostPrcType
   ,@RequiredCostTypes         nvarchar(5)
   ,@ChangedCostType           nvarchar(1)
   ,@UM                        UMType

        ----Find domestic costs
   if @VendCurrCode = @CurrparmsCurrCode
   begin
      set @DomDutyCost = @Duty
      set @DomBrokerageCost = @Brokerage
      set @DomFreightCost = @Freight
      set @DomInsuranceCost = @Insurance
      set @DomLocFrtCost = @LocFrt
   end
   else
   begin
      EXEC @Severity = dbo.CurrCnvtSp
        @CurrCode = @VendCurrCode
      , @FromDomestic = 0
      , @UseBuyRate = 1
      , @RoundResult = 0   -- false
      , @Date = @TransDate
      , @TRate = @VendExchRate      OUTPUT
      , @Infobar = @Infobar  OUTPUT
      , @Amount1 = @Duty
      , @Result1 = @DomDutyCost    OUTPUT
      , @Amount2 = @Brokerage
      , @Result2 = @DomBrokerageCost    OUTPUT
      , @Amount3 = @Freight
      , @Result3 = @DomFreightCost    OUTPUT
      , @Amount4 = @Insurance
      , @Result4 = @DomInsuranceCost    OUTPUT
      , @Amount5 = @LocFrt
      , @Result5 = @DomLocFrtCost    OUTPUT
      , @Site = @ParmsSite
      , @DomCurrCode = @CurrparmsCurrCode

      IF @Severity <> 0
         GOTO EOF
   end

   -- Calculate Exchange Rate based on Trans Date
   IF @FixedRate <> 0 and @VendCurrCode = @DutyCurrCode
      SET @DutyExchRate = @PoExchRate
   ELSE if @CurrparmsCurrCode = @DutyCurrCode
      set @DutyExchRate = 1
   else
   BEGIN
      SET @DutyExchRate = NULL
      EXEC @Severity = dbo.CurrCnvtSp
                       @CurrCode     = @DutyCurrCode
                     , @FromDomestic = 0
                     , @UseBuyRate   = 1
                     , @RoundResult  = 0
                     , @Date         = @TransDate
                     , @TRate        = @DutyExchRate   OUTPUT
                     , @Infobar      = @Infobar OUTPUT
                     , @Amount1      = 1
                     , @Result1      = null
                     , @Site         = @ParmsSite
                     , @DomCurrCode  = @CurrparmsCurrCode

      IF @Severity <> 0
         GOTO EOF
   END

   IF @FixedRate <> 0 and @VendCurrCode = @FreightCurrCode
      SET @FreightExchRate = @PoExchRate
   ELSE if @CurrparmsCurrCode = @FreightCurrCode
      set @FreightExchRate = 1
   else
   BEGIN
      SET @FreightExchRate = NULL
      EXEC @Severity = dbo.CurrCnvtSp
                       @CurrCode       = @FreightCurrCode
                     , @FromDomestic   = 0
                     , @UseBuyRate     = 1
                     , @RoundResult    = 0
                     , @Date           = @TransDate
                     , @TRate          = @FreightExchRate   OUTPUT
                     , @Infobar        = @Infobar OUTPUT
                     , @Amount1        = 1
                     , @Result1        = null
                     , @Site           = @ParmsSite
                     , @DomCurrCode    = @CurrparmsCurrCode

      IF @Severity <> 0
         GOTO EOF
   END

   IF @FixedRate <> 0 and @VendCurrCode = @BrokCurrCode
      SET @BrokerageExchRate = @PoExchRate
   ELSE if @CurrparmsCurrCode = @BrokCurrCode
      set @BrokerageExchRate = 1
   else
   BEGIN
      SET @BrokerageExchRate = NULL
      EXEC @Severity = dbo.CurrCnvtSp
                        @CurrCode     = @BrokCurrCode
                      , @FromDomestic = 0
                      , @UseBuyRate   = 1
                      , @RoundResult  = 0
                      , @Date         = @TransDate
                      , @TRate        = @BrokerageExchRate   OUTPUT
                      , @Infobar      = @Infobar OUTPUT
                      , @Amount1      = 1
                      , @Result1      = null
                      , @Site         = @ParmsSite
                      , @DomCurrCode  = @CurrparmsCurrCode

      IF @Severity <> 0
         GOTO EOF
   END

   IF @FixedRate <> 0 and @VendCurrCode = @InsuranceCurrCode
      SET @InsuranceExchRate = @PoExchRate
   ELSE if @CurrparmsCurrCode = @InsuranceCurrCode
      set @InsuranceExchRate = 1
   else
   BEGIN
      SET @InsuranceExchRate = NULL
      EXEC @Severity = dbo.CurrCnvtSp
                       @CurrCode     = @InsuranceCurrCode
                     , @FromDomestic = 0
                     , @UseBuyRate   = 1
                     , @RoundResult  = 0
                     , @Date         = @TransDate
                     , @TRate        = @InsuranceExchRate OUTPUT
                     , @Infobar      = @Infobar OUTPUT
                     , @Amount1      = 1
                     , @Result1      = null
                     , @Site         = @ParmsSite
                     , @DomCurrCode  = @CurrparmsCurrCode

      IF @Severity <> 0
         GOTO EOF
   END

   IF @FixedRate <> 0 and @VendCurrCode = @LocFrtCurrCode
      SET @LocFrtExchRate = @PoExchRate
   ELSE if @CurrparmsCurrCode = @LocFrtCurrCode
      set @LocFrtExchRate = 1
   else
   BEGIN
      SET @LocFrtExchRate = NULL
      EXEC @Severity = dbo.CurrCnvtSp
                       @CurrCode     = @LocFrtCurrCode
                     , @FromDomestic = 0
                     , @UseBuyRate   = 1
                     , @RoundResult  = 0
                     , @Date         = @TransDate
       , @TRate        = @LocFrtExchRate   OUTPUT
                     , @Infobar      = @Infobar OUTPUT
                     , @Amount1      = 1
                     , @Result1      = null
                     , @Site         = @ParmsSite
                     , @DomCurrCode  = @CurrparmsCurrCode

      IF @Severity <> 0
         GOTO EOF
   END

   -- Find Landed costs
   EXEC dbo.POReceivingConvertCostSp
      @POVendNum          = @VendNum
      ,@PONum         = @PoNum
      ,@UnitDutyCost       = @Duty
      ,@UnitFreightCost       = @Freight
      ,@UnitBrokerageCost       = @Brokerage
      ,@UnitInsuranceCost       = @Insurance
      ,@UnitLocFrtCost       = @LocFrt
      ,@UnitDutyCostConv       = 0
      ,@UnitFreightCostConv    = 0
      ,@UnitBrokerageCostConv    = 0
      ,@UnitInsuranceCostConv    = 0
      ,@UnitLocFrtCostConv    = 0
      ,@LUnitDutyCost           = @LUnitDutyCost       output
      ,@LUnitFreightCost      = @LUnitFreightCost          output
      ,@LUnitBrokerageCost    = @LUnitBrokerageCost      output
      ,@LUnitInsuranceCost    = @LUnitInsuranceCost        output
      ,@LUnitLocFrtCost       = @LUnitLocFrtCost       output
      ,@DutyExchRate           = @DutyExchRate
      ,@FreightExchRate        = @FreightExchRate
      ,@BrokerageExchRate           = @brokerageExchRate
      ,@InsuranceExchRate          = @InsuranceExchRate
      ,@LocFrtExchRate         = @LocFrtExchRate
      ,@DutyCurrCode      = @DutyCurrCode
      ,@FreightCurrCode      = @FreightCurrCode
      ,@BrokerageCurrCode       = @BrokCurrCode
      ,@InsuranceCurrCode         = @InsuranceCurrCode
      ,@LocFrtCurrCode        = @LocFrtCurrCode
      ,@ChangedCostType       = 'C'
      ,@RequiredCostTypes      = 'FDBIL'
      ,@Item          = @Item
      ,@UM            = @PoitemUM
      ,@Infobar          = @Infobar output
      , @TransDate = @TransDate

     IF @Duty <> 0
     BEGIN
        SET @LastLcRcptDateSeq = 0

        SELECT top 1
           @LastLcRcptDateSeq = lc_rcpt.date_seq
        FROM lc_rcpt
        WHERE
           lc_rcpt.ref_num            = @PoNum
           AND lc_rcpt.ref_line_suf   = @PoLine
           AND lc_rcpt.ref_release    = @ThisPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.rcvd_date      = @TransDate
           AND lc_rcpt.lc_type        = 'D'
         order by date_seq desc

         if @DutyCurrCode = @CurrparmsCurrCode
            set @UsePlaces = @DomCurrPlaces
         else if @DutyCurrCode = @PoCurrCode
            set @UsePlaces = @PoPlaces
         else
            select @UsePlaces = places
            from currency with (readuncommitted)
            where curr_code = @DutyCurrCode

        INSERT INTO lc_rcpt  (    ref_num
                                , ref_line_suf
                                , ref_release
                                , rcvd_date
                                , date_seq
                                , grn_num
                                , lc_type
                                , qty_ordered
                                , qty_received
                                , unit_cost
                                , rcvd_amt
                                , vch_amt
                                , vouchered
                                , voucher
                                , vend_num
                                , ref_type
                                , exch_rate
                             )
        VALUES   (    @PoNum
                    , @PoLine
                    , @ThisPoRelease
                    , @TransDate
                    , @LastLcRcptDateSeq + 1
                    , @GrnNum
                    , 'D'
                    , @QtyToReceive
                    , @QtyToReceive
                    , @DomDutyCost
                    , round(@QtyToReceive * @LUnitDutyCost, @UsePlaces)
                  , 0
                    , 0
                    , 0
                    , @DutyVendNum
                    , 'P'
                    , @DutyExchRate
                 )
     END

     IF @Freight <> 0
     BEGIN
        SET @LastLcRcptDateSeq = 0

        SELECT top 1
           @LastLcRcptDateSeq = lc_rcpt.date_seq
        FROM lc_rcpt
        WHERE
           lc_rcpt.ref_num            = @PoNum
           AND lc_rcpt.ref_line_suf   = @PoLine
           AND lc_rcpt.ref_release    = @ThisPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.rcvd_date      = @TransDate
           AND lc_rcpt.lc_type        = 'F'
         order by date_seq desc

         if @FreightCurrCode = @CurrparmsCurrCode
            set @UsePlaces = @DomCurrPlaces
         else if @FreightCurrCode = @PoCurrCode
            set @UsePlaces = @PoPlaces
         else
            select @UsePlaces = places
            from currency with (readuncommitted)
            where curr_code = @FreightCurrCode

        INSERT INTO lc_rcpt  (    ref_num
                                , ref_line_suf
                                , ref_release
                                , rcvd_date
                                , date_seq
                                , grn_num
                                , lc_type
                                , qty_ordered
                                , qty_received
                                , unit_cost
                                , rcvd_amt
                                , vch_amt
                                , vouchered
                                , voucher
                                , vend_num
                                , ref_type
                                , exch_rate
                             )
        VALUES   (    @PoNum
                    , @PoLine
                    , @ThisPoRelease
                    , @TransDate
                    , @LastLcRcptDateSeq + 1
                    , @GrnNum
                    , 'F'
                    , @QtyToReceive
                    , @QtyToReceive
                    , @DomFreightCost
                    , round(@QtyToReceive * @LUnitFreightCost, @UsePlaces)
                    , 0
                    , 0
                    , 0
                    , @FreightVendNum
                    , 'P'
                    , @FreightExchRate
                 )
     END

     IF @Brokerage <> 0
     BEGIN
        SET @LastLcRcptDateSeq = 0

        SELECT top 1
           @LastLcRcptDateSeq = lc_rcpt.date_seq
        FROM lc_rcpt
        WHERE
           lc_rcpt.ref_num            = @PoNum
           AND lc_rcpt.ref_line_suf   = @PoLine
           AND lc_rcpt.ref_release    = @ThisPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.rcvd_date      = @TransDate
           AND lc_rcpt.lc_type        = 'B'
         order by date_seq desc

         if @BrokcurrCode = @CurrparmsCurrCode
            set @UsePlaces = @DomCurrPlaces
         else if @BrokcurrCode = @PoCurrCode
            set @UsePlaces = @PoPlaces
         else
            select @UsePlaces = places
            from currency with (readuncommitted)
            where curr_code = @BrokcurrCode

        INSERT INTO lc_rcpt  (    ref_num
                                , ref_line_suf
                                , ref_release
                                , rcvd_date
                                , date_seq
                                , grn_num
                                , lc_type
                                , qty_ordered
                                , qty_received
                                , unit_cost
                                , rcvd_amt
                                , vch_amt
                                , vouchered
                                , voucher
                                , vend_num
                                , ref_type
                                , exch_rate
                             )
        VALUES   (    @PoNum
                    , @PoLine
                    , @ThisPoRelease
                    , @TransDate
                    , @LastLcRcptDateSeq + 1
                    , @GrnNum
                    , 'B'
                    , @QtyToReceive
                    , @QtyToReceive
                    , @DomBrokerageCost
                    , round(@QtyToReceive * @LUnitBrokerageCost, @UsePlaces)
                    , 0
                    , 0
                    , 0
                    , @BrokerageVendNum
                    , 'P'
                    , @BrokerageExchRate
                 )
     END


     IF @Insurance <> 0
     BEGIN
        SET @LastLcRcptDateSeq = 0

        SELECT top 1
           @LastLcRcptDateSeq = lc_rcpt.date_seq
        FROM lc_rcpt
        WHERE
           lc_rcpt.ref_num            = @PoNum
           AND lc_rcpt.ref_line_suf   = @PoLine
           AND lc_rcpt.ref_release    = @ThisPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.rcvd_date      = @TransDate
           AND lc_rcpt.lc_type        = 'I'
         order by date_seq desc

         if @InsuranceCurrCode = @CurrparmsCurrCode
            set @UsePlaces = @DomCurrPlaces
         else if @InsuranceCurrCode = @PoCurrCode
            set @UsePlaces = @PoPlaces
         else
            select @UsePlaces = places
            from currency with (readuncommitted)
            where curr_code = @InsuranceCurrCode

        INSERT INTO lc_rcpt  (    ref_num
                                , ref_line_suf
                                , ref_release
                                , rcvd_date
                                , date_seq
                                , grn_num
                                , lc_type
                                , qty_ordered
                                , qty_received
                                , unit_cost
                                , rcvd_amt
                                , vch_amt
                                , vouchered
                                , voucher
                                , vend_num
                                , ref_type
                                , exch_rate
                             )
        VALUES   (    @PoNum
                    , @PoLine
                    , @ThisPoRelease
                    , @TransDate
                    , @LastLcRcptDateSeq + 1
                    , @GrnNum
                    , 'I'
                    , @QtyToReceive
                    , @QtyToReceive
                    , @DomInsuranceCost
                    , round(@QtyToReceive * @LUnitInsuranceCost, @UsePlaces)
                    , 0
                    , 0
                    , 0
                    , @InsuranceVendNum
                    , 'P'
                    , @InsuranceExchRate
                 )
     END


      IF @LocFrt <> 0
     BEGIN
        SET @LastLcRcptDateSeq = 0

        SELECT top 1
           @LastLcRcptDateSeq = lc_rcpt.date_seq
        FROM lc_rcpt
        WHERE
           lc_rcpt.ref_num            = @PoNum
           AND lc_rcpt.ref_line_suf   = @PoLine
           AND lc_rcpt.ref_release    = @ThisPoRelease
           AND lc_rcpt.ref_type       = 'P'
           AND lc_rcpt.rcvd_date      = @TransDate
           AND lc_rcpt.lc_type        = 'L'
         order by date_seq desc

         if @LocFrtCurrCode = @CurrparmsCurrCode
            set @UsePlaces = @DomCurrPlaces
         else if @LocFrtCurrCode = @PoCurrCode
            set @UsePlaces = @PoPlaces
         else
            select @UsePlaces = places
            from currency with (readuncommitted)
            where curr_code = @LocFrtCurrCode

        INSERT INTO lc_rcpt  (    ref_num
  , ref_line_suf
                                , ref_release
                                , rcvd_date
                                , date_seq
                                , grn_num
                                , lc_type
                                , qty_ordered
                                , qty_received
                                , unit_cost
                                , rcvd_amt
                                , vch_amt
                                , vouchered
                                , voucher
                                , vend_num
                                , ref_type
                                , exch_rate
                             )
        VALUES   (    @PoNum
                    , @PoLine
                    , @ThisPoRelease
                    , @TransDate
                    , @LastLcRcptDateSeq + 1
                    , @GrnNum
                    , 'L'
                    , @QtyToReceive
                    , @QtyToReceive
                    , @DomLocFrtCost
                    , round(@QtyToReceive * @LUnitLocFrtCost, @UsePlaces)
                    , 0
                    , 0
                    , 0
                    , @LocFrtVendNum
                    , 'P'
                    , @LocFrtExchRate
                 )
     END


   END   /* IF @QtyToReceive > 0 AND @Return = 0 */
   ELSE IF @QtyToReceive < 0 AND @Return = 0
   BEGIN
      IF (@Duty <> 0 OR @Freight <> 0 OR @Brokerage <> 0 OR @Insurance <> 0 OR @LocFrt <> 0) AND @GrnNum IS NOT NULL
      SELECT
           @DutyVendNum       = grn_hdr.duty_vend_num
         , @FreightVendNum    = grn_hdr.freight_vend_num
         , @BrokerageVendNum  = grn_hdr.brokerage_vend_num
         , @InsuranceVendNum  = grn_hdr.ins_vend_num
         , @LocFrtVendNum     = grn_hdr.loc_frt_vend_num
      FROM grn_hdr
      WHERE grn_hdr.vend_num = @VendNum
         AND grn_hdr.grn_num = @GrnNum
   END

  IF @QtyToReceive <> 0
  BEGIN
     IF @VendLcrNum IS NOT NULL AND @Return = 0
     BEGIN
        DECLARE
           @VendLcrCurrCode  CurrCodeType

        SELECT
           @VendLcrCurrCode = vend_lcr.curr_code
        FROM vend_lcr
        WHERE vend_lcr.vend_num = @VendNum
           AND vend_lcr.vend_lcr_num = @VendLcrNum

        IF @VendLcrCurrCode IS NOT NULL  -- "available vend-lcr"
        BEGIN
           DECLARE
              @ThisRcvdValue AmountType

           SET @ThisRcvdValue = round(@QtyToReceive * @PoitemUnitMatCost, @PoPlaces)

           IF @VendLcrCurrCode <> @PoCurrCode
           BEGIN
              SET @ExchRate =   CASE
                                   WHEN @FixedRate <> 0
                                      THEN
                                         @PoExchRate
                                   ELSE
                                      NULL
                                END

              EXEC @Severity = [dbo].[2CurrCnvtSp]
                                  @FromCurrCode   = @PoCurrCode
                                , @UseBuyRate     = 1
                                , @RoundResult    = 1
                                , @Date           = NULL
                                , @TRate          = @ExchRate       OUTPUT
                                , @Infobar        = @Infobar OUTPUT
                                , @Amount1        = @ThisRcvdValue
                                , @Result1        = @ThisRcvdValue  OUTPUT
                                , @Site = @ParmsSite
                                , @ToCurrCode = @VendLcrCurrCode

            IF @Severity <> 0
                GOTO EOF
           END

           UPDATE vend_lcr
           SET rcvd_value = rcvd_value + @ThisRcvdValue
           FROM vend_lcr
           WHERE vend_lcr.vend_num = @VendNum
              AND vend_lcr.vend_lcr_num = @VendLcrNum

        END
     END   /* IF @VendLcrNum IS NOT NULL AND @Return = 0 */

     DECLARE
        @RcptRate   ExchRateType

     SET @RcptRate = @ExchRate

     IF @HaveItem <> 0
     BEGIN
        IF NOT EXISTS (   SELECT 1
                          FROM prodcode with (readuncommitted)
                          WHERE
                             product_code = @ProductCode)
        BEGIN
           EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                      , 'E=NoExistFor1'
                                      , '@prodcode'
                                      , '@item'
                                      , '@item.item'
                                      , @Item

           EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                      , 'I=IsCompare'
                                      , '@item.product_code'
                                      , @ProductCode

           GOTO EOF
        END

        DECLARE
             @PcvAcct           AcctType
           , @ProdvarRowPointer RowPointerType

        SELECT
             @PcvAcct           = prodvar.pcv_acct
           , @ProdvarRowPointer = prodvar.RowPointer
        FROM prodvar with (readuncommitted)
        WHERE prodvar.product_code = @ProductCode

        IF @ProdvarRowPointer IS NULL
        BEGIN
           EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                      , 'E=NoExistFor1'
                                      , '@prodvar'
                                      , '@item'
                                      , '@item.item'
                                      , @Item

           EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                      , 'I=IsCompare'
                                      , '@item.product_code'
                                      , @ProductCode

           GOTO EOF
        END

        IF @ItemCostType = 'S' AND @PcvAcct IS NULL
        BEGIN
           EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                      , 'E=NoCompare1'
                                      , '@prodvar.pcv_acct', @PcvAcct
                                      , '@prodvar'
                                      , '@prodvar.product_code'
                                      , @ProductCode

           GOTO EOF
        END

        -- Serial# prompting was here in original algorithm.
        -- Assume our caller has already created the appropriate tmp_ser records (used below).

        DECLARE
             @CanInsertLoc                  PrivilegeType
           , @ItemStockroomDetailFormName   InfobarType
           , @CanInsertLot                  PrivilegeType
           , @LotFormName                   InfobarType
           , @MsgArg                        InfobarType

        SET @ItemStockroomDetailFormName = 'ItemStockroomLocations'
        SET @CanInsertLoc                = dbo.CanAny('Insert', @ItemStockroomDetailFormName)
        SET @LotFormName                 = 'Lots'
        SET @CanInsertLot                = dbo.CanAny('Insert', @LotFormName)

        IF @LotTracked <> 0
        BEGIN
           DECLARE
                @LotLocRowPointer  RowPointerType
              , @LotLocQtyOnHand   QtyUnitType

           SELECT
                @LotLocRowPointer  = lot_loc.RowPointer
              , @LotLocQtyOnHand   = lot_loc.qty_on_hand
           FROM lot_loc
           WHERE
              lot_loc.whse      = @PoitemWhse
              AND lot_loc.item  = @Item
              AND lot_loc.loc   = @Loc
              AND lot_loc.lot   = @Lot

           IF @LotLocRowPointer IS NULL
           BEGIN
               if not exists (select 1 from lot with (readuncommitted)
                  where lot.item = @Item
                  and lot.lot = @Lot)
               begin
                 IF @CanInsertLot = 0
                 BEGIN
                    EXEC @Severity = dbo.MsgAppSp
                       @Infobar OUTPUT
                       , 'E=NoFunct'
                       , '@permit.can_add'
                       , '@Lot'

                    GOTO EOF
                 END

             IF @ItemLotTracked = 0 OR @ItemRevisionTracked = 0
               SET @PoItemRevision = NULL

                 EXEC @Severity = dbo.LotAddSp
                      @Item     = @Item
                    , @Lot      = @Lot
                    , @RcvdQty  = @QtyToReceive
                    , @FromPO   = 0               -- ???  See BUG# 29190
                    , @VendLot  = NULL
                    , @Revision = @PoItemRevision
                    , @Infobar  = @Infobar  OUTPUT

                 IF @Severity > 0
                    GOTO EOF
               end

              DECLARE
                   @LotLocMatlCost    CostPrcType
                 , @LotLocLbrCost     CostPrcType
                 , @LotLocVovhdCost   CostPrcType
                 , @LotLocFovhdCost   CostPrcType
                 , @LotLocOutCost     CostPrcType
                 , @LotLocUnitCost    CostPrcType

              IF @ItemCostMethod = 'S'
                 IF @QtyToReceive < 0 OR @Return <> 0
                 BEGIN
                     if @PoCurrCode != @CurrparmsCurrCode
                     begin
                        EXEC @Severity = dbo.CurrCnvtSp
                          @CurrCode       = @PoCurrCode
                        , @FromDomestic   = 0
                        , @UseBuyRate     = 1
                        , @RoundResult    = 0
                        , @Date           = @TransDate
                        , @TRate          = @ExchRate
                        , @Infobar        = @Infobar output
                        , @Amount1        = @TranCost
                        , @Result1        = @DomCost OUTPUT
                        , @Site           = @ParmsSite
                        , @DomCurrCode    = @CurrparmsCurrCode

                        IF @Severity <> 0
                           GOTO EOF
                     end
                     else
                        set @DomCost = @TranCost

                    SET @LotLocMatlCost  =  CASE
                                               WHEN @DomCost IS NOT NULL
                                                  THEN
                                                     @DomCost
                                                  ELSE
                                                     0
                                            END
                    SET @LotLocLbrCost   = 0
                    SET @LotLocFovhdCost = 0
                    SET @LotLocVovhdCost = 0
                    SET @LotLocOutCost   = 0
                    SET @LotLocUnitCost  = @LotLocMatlCost
                 END
                 ELSE
                 BEGIN
                    SET @LotLocMatlCost  = @ItemMatlCost
                    SET @LotLocLbrCost   = @ItemLbrCost
                    SET @LotLocFovhdCost = @ItemFovhdCost
                    SET @LotLocVovhdCost = @ItemVovhdCost
                    SET @LotLocOutCost   = @ItemOut
                    SET @LotLocUnitCost  = @ItemUnitCost
                 END
              ELSE
              BEGIN
                 SET @LotLocMatlCost  = 0
                 SET @LotLocLbrCost   = 0
                 SET @LotLocFovhdCost = 0
                 SET @LotLocVovhdCost = 0
                 SET @LotLocOutCost   = 0
                 SET @LotLocUnitCost  = 0
              END

              -- Need to set @LotLocRowPointer for the IF statement far below
              SET @LotLocRowPointer = NEWID()

              INSERT INTO lot_loc  (    RowPointer
                                      , whse
                                      , item
                                      , loc
                                      , lot
                                      , matl_cost
                                      , lbr_cost
                                      , fovhd_cost
                                      , vovhd_cost
                                      , out_cost
                                      , unit_cost
                                   )
              VALUES   (    @LotLocRowPointer
                          , @PoitemWhse
                          , @Item
                          , @Loc
                          , @Lot
                          , @LotLocMatlCost
                          , @LotLocLbrCost
                          , @LotLocFovhdCost
                          , @LotLocVovhdCost
                          , @LotLocOutCost
                          , @LotLocUnitCost
                       )
           END /* IF not available lot_loc */
        END /* IF @LotTracked */

        DECLARE
             @ItemlocRowPointer RowPointerType
           , @ItemlocInvAcct    AcctType
           , @ItemlocLbrAcct    AcctType
           , @ItemlocFovhdAcct  AcctType
           , @ItemlocVovhdAcct  AcctType
           , @ItemlocOutAcct    AcctType
           , @ItemlocQtyOnHand  QtyUnitType
           , @MrbFlag           ListYesNoType

        SELECT
             @ItemlocRowPointer = itemloc.RowPointer
           , @ItemlocInvAcct    = itemloc.inv_acct
           , @ItemlocLbrAcct    = itemloc.lbr_acct
           , @ItemlocFovhdAcct  = itemloc.fovhd_acct
           , @ItemlocVovhdAcct  = itemloc.vovhd_acct
           , @ItemlocOutAcct    = itemloc.out_acct
           , @ItemlocQtyOnHand  = itemloc.qty_on_hand
           , @MrbFlag           = itemloc.mrb_flag
        FROM itemloc
        WHERE
           itemloc.whse = @PoitemWhse
           AND itemloc.item = @Item
           AND itemloc.loc = @Loc
           AND itemloc.loc_type = 'S'

        IF @ItemLocRowPointer IS NULL
        BEGIN
           -- Workaround BrainDead SQL Limitation:
           SET @MsgArg = '@#' + @ItemStockroomDetailFormName

           EXEC @Severity = dbo.ItemLocCheckSp    @PItem          = @Item
                                            , @PWhse          = @PoitemWhse
                                            , @PSite          = @ParmsSite
                                            , @PLoc           = @Loc
                                            , @PIlocCanAdd    = @CanInsertLoc
                                            -- Workaround BrainDead SQL Limitation:
                                            , @PIlocTrnFunct  = @MsgArg
                                            , @Infobar        = @Infobar        OUTPUT
           IF @Severity > 0
              GOTO EOF
        END

        IF @ParmsPostJour <> 0
        BEGIN
           IF @ItemlocinvAcct IS NULL
           BEGIN
              EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                         , 'E=NoCompare3'
                                         , '@itemloc.inv_acct'
                                         , @ItemlocinvAcct
                                         , '@itemloc'
                                         , '@itemloc.whse'
                                         , @PoitemWhse
                                         , '@itemloc.item'
                                         , @Item
                                         , '@itemloc.loc'
                                         , @Loc

              GOTO EOF
           END

           IF @ItemloclbrAcct IS NULL
           BEGIN
              EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                         , 'E=NoCompare3'
                                         , '@itemloc.lbr_acct'
                                         , @ItemloclbrAcct
                                         , '@itemloc'
                                         , '@itemloc.whse'
                                         , @PoitemWhse
                               , '@itemloc.item'
                                         , @Item
                                         , '@itemloc.loc'
                                         , @Loc

              GOTO EOF
           END

           IF @ItemlocfovhdAcct IS NULL
           BEGIN
              EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                         , 'E=NoCompare3'
                                         , '@itemloc.fovhd_acct'
                                         , @ItemlocfovhdAcct
                                         , '@itemloc'
                                         , '@itemloc.whse'
                                         , @PoitemWhse
                                         , '@itemloc.item'
                                         , @Item
                                         , '@itemloc.loc'
                                         , @Loc

              GOTO EOF
           END

           IF @ItemlocvovhdAcct IS NULL
           BEGIN
              EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                         , 'E=NoCompare3'
                                         , '@itemloc.vovhd_acct'
                                         , @ItemlocvovhdAcct
                                         , '@itemloc'
                                         , '@itemloc.whse'
                                         , @PoitemWhse
                                         , '@itemloc.item'
                                         , @Item
                                         , '@itemloc.loc'
                                         , @Loc

              GOTO EOF
           END

           IF @ItemlocoutAcct IS NULL
           BEGIN
              EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                         , 'E=NoCompare3'
                                         , '@itemloc.out_acct'
                                         , @ItemlocoutAcct
                                         , '@itemloc'
                                         , '@itemloc.whse'
                                         , @PoitemWhse
                                         , '@itemloc.item'
                                         , @Item
                                         , '@itemloc.loc'
                                         , @Loc

              GOTO EOF
           END
        END

        IF @NegFlag = 0
        BEGIN
           IF (@Return <> 0  AND  @QtyToReceive > @ItemLocQtyOnHand)
                 OR (@Return = 0 AND @QtyToReceive < 0 AND -@QtyToReceive > @ItemLocQtyOnHand)
           BEGIN
              EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                         , 'E=NoCompare'
                                         , '@poitem.qty_received'
                                         , @QtyToReceive

              EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                         , 'E=IsCompare3'
                                         , '@itemloc.qty_on_hand'
                                         , @ItemLocQtyOnHand
                                         , '@itemloc'
                                         , '@itemloc.whse'
                                         , @PoitemWhse
                                         , '@itemloc.item'
                                         , @Item
                                         , '@itemloc.loc'
                                         , @Loc

              GOTO EOF
           END

           IF @LotTracked <> 0
              IF (@Return <> 0  AND  @QtyToReceive > @LotLocQtyOnHand)
                    OR (@Return = 0 AND @QtyToReceive < 0 AND -@QtyToReceive > @LotLocQtyOnHand)
              BEGIN
                 EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                            , 'E=NoCompare'
                                         , '@poitem.qty_received'
                                            , @QtyToReceive

                 EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                            , 'E=IsCompare3'
                                            , '@lot_loc.qty_on_hand'
                                            , @LotLocQtyOnHand
                                            , '@lot_loc'
                                            , '@lot_loc.whse'
                                            , @PoitemWhse
                                            , '@lot_loc.item'
                                            , @Item
                                            , '@lot_loc.loc'
                                            , @Loc

                 GOTO EOF
              END
        END
     END   /* IF @HaveItem <> 0 */

     /* POST MATERIAL TRANSACTION */
     DECLARE
          @MatltranTransType MatlTransTypeType
        , @MatltranQty       QtyUnitType

     SET @MatltranTransType  =  CASE
                                   WHEN @Return <> 0
                                      THEN
                                         'W'
                                   ELSE
                                      'R'
                                END
     SET @MatltranQty        =  CASE
                                   WHEN @Return <> 0
                                      THEN
                                         -@QtyToReceive
                                   ELSE
                                      @QtyToReceive
                                END

     IF @Return = 0
     BEGIN
        --Exclude Item surcharge from the update to poitem costs
         update poitem
         set item_cost                  = ISNULL(@Cost, poitem.item_cost) + @TaxAmount - ISNULL(@Surcharge,0)
           , poitem.export_value               = CASE WHEN ISNULL(@TransExportValuetoDom,0) = 0 THEN ISNULL(@Cost, poitem.item_cost) + @TaxAmount - ISNULL(@Surcharge,0)
                                                 ELSE poitem.export_value END
           , poitem.unit_mat_cost              = ISNULL(@Material, poitem.unit_mat_cost) + @TaxAmount - ISNULL(@Surcharge,0)
           , poitem.unit_duty_cost             = ISNULL(@Duty, poitem.unit_duty_cost)
           , poitem.unit_freight_cost          = ISNULL(@Freight, poitem.unit_freight_cost)
           , poitem.unit_brokerage_cost        = ISNULL(@Brokerage, poitem.unit_brokerage_cost)
           , poitem.unit_insurance_cost        = ISNULL(@Insurance,poitem.unit_insurance_cost)
           , poitem.unit_loc_frt_cost          = ISNULL(@LocFrt, poitem.unit_loc_frt_cost)
           , poitem.item_cost_conv             =  CASE WHEN @Tran1UM = @PoitemUM THEN
                                                           ISNULL((@TranCost+ @TaxAmountConv - ISNULL(@Surcharge,0)), (poitem.item_cost_conv - ISNULL(@Surcharge,0)))
                                                     ELSE
                                                        CASE WHEN @Cost IS NOT NULL THEN
                                                                 dbo.UomConvAmt((@Cost + @TaxAmountConv - ISNULL(@Surcharge,0)), @ConvFactor, 'From Base')
                                                           ELSE poitem.item_cost_conv - dbo.UomConvAmt(ISNULL(@Surcharge,0), @ConvFactor, 'From Base')
                                                        END
                                                  END
           , poitem.unit_mat_cost_conv         =  CASE WHEN @Tran1UM = @PoitemUM THEN
                                                           ISNULL((@TranMaterial + @TaxAmountConv - ISNULL(@Surcharge,0)), (poitem.unit_mat_cost_conv - ISNULL(@Surcharge,0)))
                                                     ELSE
                                                        CASE WHEN @Material IS NOT NULL THEN
                                                         dbo.UomConvAmt((@Material + @TaxAmountConv - ISNULL(@Surcharge,0)), @ConvFactor, 'From Base')
                                                           ELSE
                                                              poitem.unit_mat_cost_conv - dbo.UomConvAmt(ISNULL(@Surcharge,0), @ConvFactor, 'From Base')
                                                        END
                                                  END
           , poitem.unit_duty_cost_conv        =  CASE WHEN @Tran1UM = @PoitemUM THEN
                                                           ISNULL(@TranDuty, poitem.unit_duty_cost_conv)
                                                     ELSE
                                                        CASE WHEN @Duty IS NOT NULL THEN
                                                                 dbo.UomConvAmt(@Duty, @ConvFactor, 'From Base')
                                                              ELSE poitem.unit_duty_cost_conv
                                                        END
                                                  END
           , poitem.unit_freight_cost_conv     =  CASE WHEN @Tran1UM = @PoitemUM THEN
                                                           ISNULL(@TranFreight, poitem.unit_freight_cost_conv)
                                                     ELSE
                                                        CASE WHEN @Freight IS NOT NULL THEN
                                                                 dbo.UomConvAmt(@Freight, @ConvFactor, 'From Base')
                                                           ELSE
                                                              poitem.unit_freight_cost_conv
                                                        END
                                                  END
           , poitem.unit_brokerage_cost_conv   =  CASE WHEN @Tran1UM = @PoitemUM THEN
                                                           ISNULL(@TranBrokerage, poitem.unit_brokerage_cost_conv)
                                                     ELSE
                                                        CASE WHEN @Brokerage IS NOT NULL THEN
                                                                 dbo.UomConvAmt(@Brokerage, @ConvFactor, 'From Base')
                                                           ELSE
                                                              poitem.unit_brokerage_cost_conv
                                                        END
                                                  END

           , poitem.unit_insurance_cost_conv   =  CASE WHEN @Tran1UM = @PoitemUM THEN
                                                           ISNULL(@TranInsurance, poitem.unit_insurance_cost_conv)
                                                     ELSE
                                                        CASE WHEN @Insurance IS NOT NULL THEN
                                                                 dbo.UomConvAmt(@Insurance, @ConvFactor, 'From Base')
                                                           ELSE
                                                              poitem.unit_insurance_cost_conv
                                                        END
                                                  END

           , poitem.unit_loc_frt_cost_conv   =  CASE WHEN @Tran1UM = @PoitemUM THEN
                                                           ISNULL(@TranLocFrt, poitem.unit_loc_frt_cost_conv)
                                                     ELSE
                                                        CASE WHEN @LocFrt IS NOT NULL THEN
                                                                 dbo.UomConvAmt(@LocFrt, @ConvFactor, 'From Base')
                                                           ELSE
                                                              poitem.unit_loc_frt_cost_conv
                                                        END
                                                  END

           , poitem.manufacturer_id   =  CASE WHEN @LotTracked <> 0 THEN
                                                           ISNULL(@ManufacturerId, poitem.manufacturer_id)
                                                     ELSE
                                                           poitem.manufacturer_id
                                                  END

           , poitem.manufacturer_item   =  CASE WHEN @LotTracked <> 0 THEN
                                                           ISNULL(@ManufacturerItem, poitem.manufacturer_item)
                                                     ELSE
                                                           poitem.manufacturer_item
                                                  END
         from @poitems as poitem
         where RowPointer = @PoitemRowPointer
     END   /* @Return = 0 */

     DECLARE
          @PoitemItemCost    CostPrcType
        , @PoitemStat        PoitemStatType
        , @PoitemQtyVoucher  QtyUnitNoNegType
        , @PoitemRefType     RefTypeIJKOTType
        , @PoitemRefNum      CoJobProjTrnNumType
        , @PoitemRefLineSuf  CoLineSuffixProjTaskTrnLineType
        , @PoitemRefRelease  CoReleaseOperNumType

     SELECT
          @PoitemQtyVoucher  = poitem.qty_voucher
        , @PoitemRefType     = poitem.ref_type
        , @PoitemRefNum      = poitem.ref_num
        , @PoitemRefLineSuf  = poitem.ref_line_suf
        , @PoitemRefRelease  = poitem.ref_release
     FROM poitem
     WHERE poitem.RowPointer = @PoitemRowPointer

     SELECT
       @PoitemStat        = poitem.stat
     , @PoitemItemCost    = (poitem.item_cost - @TaxAmount)
     FROM @poitems as poitem
     WHERE poitem.RowPointer = @PoitemRowPointer

     DECLARE
          @DCost       CostPrcType
        , @DMaterial   CostPrcType
        , @DDuty       CostPrcType
        , @DFreight    CostPrcType
        , @DBrokerage  CostPrcType
        , @DInsurance  CostPrcType
        , @DLocFrt     CostPrcType

      IF @CurrparmsCurrCode = @PoCurrCode
      BEGIN
         IF @ItemContent <> 0 AND @Return = 0
         BEGIN
            SET @DCost = @PoitemItemCost + @Surcharge
         END
         ELSE
         BEGIN
            SET @DCost = @PoitemItemCost
         END

         SET @DMaterial = @Material
      END
      ELSE
      BEGIN
         EXEC @Severity = dbo.CurrCnvtSp     @CurrCode       = @PoCurrCode
                       , @FromDomestic   = 0
                       , @UseBuyRate     = 1
                       , @RoundResult    = 0
                       , @Date           = @TransDate
                       , @TRate          = @ExchRate       OUTPUT
                       , @Infobar        = @Infobar OUTPUT
                       , @Amount1        = @PoitemItemCost
                       , @Result1        = @DCost          OUTPUT
                       , @Amount2        = @Material
                       , @Result2        = @DMaterial      OUTPUT
                       , @Amount3        = @Surcharge
                       , @Result3        = @DomSurcharge      OUTPUT
                        , @Site = @ParmsSite
                        , @DomCurrCode = @CurrparmsCurrCode

         IF @Severity <> 0
            GOTO EOF

         IF @ItemContent <> 0 AND @Return = 0
         BEGIN
            set @DCost = @DCost + @DomSurcharge
         END
      END

     IF @HaveItem = 0 AND @Return <> 0
        SET @RcptRate = @ExchRate

      if @CurrparmsCurrCode = @PoCurrCode
      begin
         set @DDuty = @Duty
         set @DFreight = @Freight
         set @DBrokerage = @Brokerage
         set @DInsurance = @Insurance
         set @DLocFrt = @LocFrt
      end
      else
         EXEC @Severity = dbo.CurrCnvtSp     @CurrCode       = @PoCurrCode
                       , @FromDomestic   = 0
                       , @UseBuyRate     = 1
                       , @RoundResult    = 0
                       , @Date           = @TransDate
                       , @TRate          = @ExchRate       OUTPUT
                       , @Infobar        = @Infobar OUTPUT
                       , @Amount1        = @Duty
                       , @Result1        = @DDuty          OUTPUT
                       , @Amount2        = @Freight
                       , @Result2        = @DFreight       OUTPUT
                       , @Amount3        = @Brokerage
                       , @Result3        = @DBrokerage     OUTPUT
                       -----------------
                       , @Amount4        = @Insurance
                       , @Result4        = @DInsurance     OUTPUT
                       , @Amount5        = @LocFrt
                       , @Result5        = @DLocFrt     OUTPUT
                       ------------------
                       , @Site = @ParmsSite
                       , @DomCurrCode = @CurrparmsCurrCode

    IF @Severity <> 0
        GOTO EOF

     /* get Purchase Overhead Cost */
     DECLARE
       @PurchOvhd_Type PurchOvhdType
     , @PurchOvhd      OverheadRateType
     , @PurchOvhdCost  CostPrcType

     SET @PurchOvhdCost = 0
     if @ItemPMTCode = 'P'
        SELECT
          @PurchOvhd_Type = prodcode.purchovhd_type
        , @PurchOvhd      = prodcode.purchovhd
        FROM prodcode with (readuncommitted)
        where prodcode.product_code = @ProductCode

     IF @PurchOvhd_Type = 'A'
       SET @PurchOvhdCost = @PurchOvhd
     else IF @PurchOvhd_Type = 'R'
       SET @PurchOvhdCost = @DMaterial * @PurchOvhd

     /* matltran record might be needed by PoReceivingTrxInvSp, so write it now! */
     DECLARE
        @MatltranRowPointer  RowPointer

     SET @MatltranRowPointer = NEWID()

     INSERT INTO matltran (
       trans_date
     , item
     , whse
     , loc
     , lot
     , ref_type
     , ref_num
     , ref_line_suf
     , ref_release
     , user_code
     , trans_type
     , qty
     , reason_code
     , cost
     , matl_cost
     , fovhd_cost /* Pur Ovhd */
     , RowPointer
     , import_doc_id
     , emp_num
     , document_num
     , TH_vend_inv_num
     )
     VALUES (
       @TransDate
     , @Item
     , @PoitemWhse
     , @Loc
     , @Lot
     , 'P'
     , @PoNum
     , @PoLine
     , @ThisPoRelease
     , @UserCode
     , @MatltranTransType
     , @MatltranQty
     , @ReasonCode
     , @DCost + @PurchOvhdCost
     , @DCost
     , @PurchOvhdCost
     , @MatltranRowPointer
     , @ImportDocId
     , @EmpNum
     , @DocumentNum
     , @VendInvNum
     )

     SET @MatltranTransNum = NULL
     SELECT @MatltranTransNum = trans_num
     FROM matltran
     WHERE RowPointer = @MatltranRowPointer

     SET @AdjQty = @MatltranQty

     SET @PoapQtyReceived = CASE WHEN @Return <> 0 THEN 0
                                 ELSE @QtyToReceive
                            END
     SET @PoapQtyReturned = CASE WHEN @Return <> 0 THEN @QtyToReceive
                                 ELSE 0
                            END

      IF @MatltranTransType = 'W'
      BEGIN
         SELECT
           @PoapItemCost = ( SUM(item_cost * qty_vouchered) / SUM(qty_vouchered) )
         FROM po_vch
         WHERE type = 'V'
         AND po_num = @PoNum
         AND po_line = @PoLine
         AND po_release = @ThisPoRelease
      END /* IF @MatltranTransType = 'W' */
      ELSE IF @QtyToReceive < 0 and @Return = 0
      BEGIN
      /* To find average item unit cost use qty and cost that is yet to be vouchered */
      /* In po_vch row only one of these columns - qty_received, qty_vouchered, qty_returned - will have a value */
         SELECT
            @PoVchExtCost = SUM(item_cost * (CASE WHEN CHARINDEX(type, 'R') > 0 THEN  qty_received
                                                  WHEN CHARINDEX(type, 'W') > 0 THEN -qty_returned
                                                  WHEN CHARINDEX(type, 'VAL') > 0 THEN 0.0
                                                  ELSE 1.0 /* type = 'F' or 'G' */
                                             END)
                               )
          , @PoVchTotalQty = SUM(CASE WHEN CHARINDEX(type, 'R') > 0 THEN qty_received
                                      WHEN CHARINDEX(type, 'W') > 0 THEN -qty_returned
                                      ELSE 0
                                 END)
         FROM po_vch
         WHERE po_num = @PoNum
         AND po_line = @PoLine
         AND po_release = @ThisPoRelease

         SET @PoapItemCost = @PoVchExtCost / (CASE WHEN @PoVchTotalQty <> 0.0 THEN @PoVchTotalQty ELSE 1.0 END)
      END /* IF @QtyToReceive < 0 and @Return = 0 */

      /* Calculate average exch rate of the vouchers.  This is required
         in order to have the debit return po_vch record contain
         an exch_rate that accurately reflects the different exhange
         rates used for the voucher records consumed by the return. */
      SET @AvgExchRate = @RcptRate
      IF @CurrparmsCurrCode <> @PoCurrCode
      BEGIN
         IF @MatltranTransType = 'W'
         BEGIN
            SET @ForCost           = 0.0
            SET @DomCost           = 0.0
            SET @ForCostTotal      = 0.0
            SET @DomCostTotal      = 0.0
            SET @ItemCost          = 0.0
            SET @PoVchQtyVouchered = 0.0
            SET @PoVchExchRate     = 1.0

            DECLARE PoVch1Crs CURSOR LOCAL FAST_FORWARD FOR
            SELECT
              item_cost
            , qty_vouchered
            , exch_rate
            , rcvd_date
            FROM po_vch
            WHERE type = 'V'
            AND po_num = @PoNum
            AND po_line = @PoLine
            AND po_release = @ThisPoRelease

            OPEN PoVch1Crs
            WHILE 1 = 1
            BEGIN
               FETCH PoVch1Crs INTO
                 @ItemCost
               , @PoVchQtyVouchered
               , @PoVchExchRate
               , @PoVchRcvdDate

               IF @@FETCH_STATUS <> 0
                  BREAK

               SET @ForCost = @ItemCost * @PoVchQtyVouchered

               EXEC @Severity = dbo.CurrCnvtSp
                                @CurrCode       = @PoCurrCode
                              , @FromDomestic   = 0
                              , @UseBuyRate     = 1
                              , @RoundResult    = 0
                              , @Date           = @PoVchRcvdDate
                              , @TRate          = @PoVchExchRate OUTPUT
                              , @Infobar        = @Infobar OUTPUT
                              , @Amount1        = @ForCost
                              , @Result1        = @DomCost OUTPUT
                              , @Site           = @ParmsSite
                              , @DomCurrCode    = @CurrparmsCurrCode

               IF @Severity <> 0
                  GOTO EOF

               SET @ForCostTotal = @ForCostTotal + @ForCost
               SET @DomCostTotal = @DomCostTotal + @DomCost

            END
            CLOSE PoVch1Crs
            DEALLOCATE PoVch1Crs

            IF @ForCostTotal <> 0 AND @DomCostTotal <> 0
            BEGIN
               IF @PORateIsDivisor = 0
                  SET @AvgExchRate = @ForCostTotal / @DomCostTotal
               ELSE
                  SET @AvgExchRate = @DomCostTotal / @ForCostTotal
            END

         END /* IF @MatltranTransType = 'W' */
         ELSE IF @QtyToReceive < 0 AND @Return = 0
         BEGIN
            SET @ForCost          = 0.0
            SET @DomCost          = 0.0
            SET @ForCostTotal     = 0.0
            SET @DomCostTotal     = 0.0
            SET @ItemCost         = 0.0
     SET @PoVchQtyReceived = 0.0
            SET @PoVchExchRate    = 1.0

            DECLARE PoVch2Crs CURSOR LOCAL FAST_FORWARD FOR
            SELECT
              item_cost
            , qty_received
            , exch_rate
            , rcvd_date
            FROM po_vch
            WHERE type = 'R'
            AND po_num = @PoNum
            AND po_line = @PoLine
            AND po_release = @ThisPoRelease

            OPEN PoVch2Crs
            WHILE 1 = 1
            BEGIN
               FETCH PoVch2Crs INTO
                 @ItemCost
               , @PoVchQtyReceived
               , @PoVchExchRate
               , @PoVchRcvdDate

               IF @@FETCH_STATUS <> 0
                  BREAK

               SET @ForCost = @ItemCost * @PoVchQtyReceived

               EXEC @Severity = dbo.CurrCnvtSp
                                @CurrCode       = @PoCurrCode
                              , @FromDomestic   = 0
                              , @UseBuyRate     = 1
                              , @RoundResult    = 0
                              , @Date           = @PoVchRcvdDate
                              , @TRate          = @PoVchExchRate OUTPUT
                              , @Infobar        = @Infobar OUTPUT
                              , @Amount1        = @ForCost
                              , @Result1        = @DomCost OUTPUT
                              , @Site           = @ParmsSite
                              , @DomCurrCode    = @CurrparmsCurrCode

               IF @Severity <> 0
                  GOTO EOF

               SET @ForCostTotal = @ForCostTotal + @ForCost
               SET @DomCostTotal = @DomCostTotal + @DomCost

            END
            CLOSE PoVch2Crs
            DEALLOCATE PoVch2Crs

            IF @ForCostTotal <> 0 AND @DomCostTotal <> 0
            BEGIN
               IF @PORateIsDivisor = 0
                  SET @AvgExchRate = @ForCostTotal / @DomCostTotal
               ELSE
                  SET @AvgExchRate = @DomCostTotal / @ForCostTotal
            END
         END /* IF @QtyToReceive < 0 AND @Return = 0 */
      END /* IF @CurrparmsCurrCode <> @PoCurrCode */

     IF @HaveItem <> 0
     BEGIN
        if @ParmsPostJour = 1
        begin
           set @ControlSite = @ParmsSite
           exec @Severity = dbo.NextControlNumberSp
              @JournalId = @TId
            , @TransDate = @TransDate
            , @ControlPrefix = @ControlPrefix output
            , @ControlSite = @ControlSite output
            , @ControlYear = @ControlYear output
            , @ControlPeriod = @ControlPeriod output
            , @ControlNumber = @ControlNumber output
            , @Infobar = @Infobar OUTPUT

             IF @Severity <> 0
                GOTO EOF
        end

        EXEC dbo.PoapGvSp    @PoNum       = @PoNum
                       , @PoLine      = @PoLine
                       , @PoRelease   = @ThisPoRelease
                       , @Type        = @MatltranTransType
                       , @PostDate    = @TransDate
                       , @QtyReceived = @PoapQtyReceived
                       , @QtyReturned = @PoapQtyReturned
                       , @ItemCost    = @PoapItemCost
                       , @ExchRate    = @AvgExchRate
                       , @GrnNum      = @GrnNum
                       , @PackNum     = @PackNum
                       , @DateSeq     = null
                       , @Infobar     = @Infobar              OUTPUT

        /* This adjustment to the itemwhse.qty-ordered field is no longer necessary
         * for return transactions.  It is now done based upon status changes.
         * That is, if the status stays (F)illed, the quantity on order amount
         * stays the same. However, if the status is changed to (O)rdered, it is
         * decreased. (The code to handle this situation is below.
        */

        DECLARE
           @ItemwhseQtyOrderedIncrease   QtyUnitType

        SET @ItemwhseQtyOrderedIncrease = 0

        IF @AdjQty > 0 AND @PoitemStat <> 'F'
           /* for Receiving transactions ONLY */
           SET @ItemwhseQtyOrderedIncrease = - dbo.MinQtySp(@AdjQty
                                                           ,dbo.MaxQtySp(0
                                                                        , @PoitemQtyOrdered
                                                                          - @PoitemQtyReceived))

        IF @AdjQty < 0 AND (@Return = 0 OR @PoitemStat <> 'F')
        BEGIN
           /* for NEGATIVE receiving transactions - add to the qty on order
            * the minimum of what was (neg) received or what is remaining */
           SET @ItemwhseQtyOrderedIncrease = dbo.MinQtySp(- @AdjQty
                                                         ,dbo.MaxQtySp(0
                                                                      , @PoitemQtyOrdered
                                                                        - @PoitemQtyReceived
                                                                        - @AdjQty))

           UPDATE @poitems
           SET stat = 'O'
           WHERE RowPointer = @PoitemRowPointer
            and stat != 'O'

           SET @PoitemStat = 'O'
        END

         if @ItemwhseQtyOrderedIncrease != 0
           IF @GRNFlag = 1
            UPDATE itemwhse
            SET    qty_ordered  = itemwhse.qty_ordered + @ItemwhseQtyOrderedIncrease
            WHERE itemwhse.item = @Item
            AND itemwhse.whse = @PoitemWhse_Orig

        UPDATE itemwhse
           SET qty_pur_ytd  = itemwhse.qty_pur_ytd + @AdjQty
             , qty_mrb      = itemwhse.qty_mrb +    CASE
                                                     WHEN @MrbFlag <> 0
                                                        THEN
                                                           @AdjQty
                                                     ELSE
                                                        0
                                                  END
             , qty_on_hand  = itemwhse.qty_on_hand +   CASE
                                                        WHEN @MrbFlag = 0
                                                           THEN
                                                              @AdjQty
                                                        ELSE
                                                           0
                                                     END
            , qty_ordered  = itemwhse.qty_ordered + case when @GRNFlag = 1 then 0 else @ItemwhseQtyOrderedIncrease end
        WHERE itemwhse.item = @Item
           AND itemwhse.whse = @PoitemWhse



        /* Note that ReceiveISp & ReceiveSp (lib/receive.i & lib/receive.p)
           require that the itemloc & lot-loc
           qty-on-hand fields be updated BEFORE the call to ReceiveISp.
        */

         UPDATE itemloc
         SET itemloc.qty_on_hand = itemloc.qty_on_hand + @AdjQty
         WHERE itemloc.RowPointer = @ItemlocRowPointer

         IF @LotLocRowPointer IS NOT NULL
            UPDATE lot_loc
            SET lot_loc.qty_on_hand = lot_loc.qty_on_hand + @AdjQty
            WHERE lot_loc.RowPointer = @LotLocRowPointer
         IF @PoitemPreassignLots = 1
            UPDATE preassigned_lot
            SET preassigned_lot.qty_received = preassigned_lot.qty_received + @AdjQty
            WHERE preassigned_lot.lot          = @Lot
              AND preassigned_lot.ref_type     = 'P'
              AND preassigned_lot.ref_num      = @PoNum
              AND preassigned_lot.ref_line_suf = @PoLine
              AND preassigned_lot.ref_release  = @ThisPoRelease

         update poitem
         set stat = buf.stat
         , unit_mat_cost = buf.unit_mat_cost
         , unit_duty_cost = buf.unit_duty_cost
         , unit_freight_cost = buf.unit_freight_cost
         , unit_brokerage_cost = buf.unit_brokerage_cost
         , unit_insurance_cost = buf.unit_insurance_cost
         , unit_loc_frt_cost = buf.unit_loc_frt_cost
         , unit_mat_cost_conv = buf.unit_mat_cost_conv
         , unit_duty_cost_conv = buf.unit_duty_cost_conv
         , unit_freight_cost_conv = buf.unit_freight_cost_conv
         , unit_brokerage_cost_conv = buf.unit_brokerage_cost_conv
         , unit_insurance_cost_conv = buf.unit_insurance_cost_conv
         , unit_loc_frt_cost_conv = buf.unit_loc_frt_cost_conv
         from @poitems as buf
            inner join poitem on
               poitem.RowPointer = buf.RowPointer

         IF @QtyToReceive < 0 OR @Return <> 0
         BEGIN
            SET @ExchRate = @AvgExchRate
            
            -- Calculate Exchange Rate based on Trans Date
            IF @FixedRate <> 0 and @VendCurrCode = @DutyCurrCode
               SET @DutyExchRate = @PoExchRate
            ELSE if @CurrparmsCurrCode = @DutyCurrCode
               set @DutyExchRate = 1
            else
            BEGIN
               SET @DutyExchRate = NULL
               EXEC @Severity = dbo.CurrCnvtSp
                                @CurrCode     = @DutyCurrCode
                              , @FromDomestic = 0
                              , @UseBuyRate   = 1
                              , @RoundResult  = 0
                              , @Date         = @TransDate
                              , @TRate        = @DutyExchRate   OUTPUT
                              , @Infobar      = @Infobar OUTPUT
                              , @Amount1      = 1
                              , @Result1      = null
                              , @Site         = @ParmsSite
                              , @DomCurrCode  = @CurrparmsCurrCode

               IF @Severity <> 0
                  GOTO EOF
            END

            IF @FixedRate <> 0 and @VendCurrCode = @FreightCurrCode
               SET @FreightExchRate = @PoExchRate
            ELSE if @CurrparmsCurrCode = @FreightCurrCode
               set @FreightExchRate = 1
            else
            BEGIN
               SET @FreightExchRate = NULL
               EXEC @Severity = dbo.CurrCnvtSp
                                @CurrCode       = @FreightCurrCode
                              , @FromDomestic   = 0
                              , @UseBuyRate     = 1
                              , @RoundResult    = 0
                              , @Date           = @TransDate
                              , @TRate          = @FreightExchRate   OUTPUT
                              , @Infobar        = @Infobar OUTPUT
                              , @Amount1        = 1
                              , @Result1        = null
                              , @Site           = @ParmsSite
                              , @DomCurrCode    = @CurrparmsCurrCode

               IF @Severity <> 0
                  GOTO EOF
            END

            IF @FixedRate <> 0 and @VendCurrCode = @BrokCurrCode
               SET @BrokerageExchRate = @PoExchRate
            ELSE if @CurrparmsCurrCode = @BrokCurrCode
               set @BrokerageExchRate = 1
            else
            BEGIN
               SET @BrokerageExchRate = NULL
               EXEC @Severity = dbo.CurrCnvtSp
                                 @CurrCode     = @BrokCurrCode
                               , @FromDomestic = 0
                               , @UseBuyRate   = 1
                               , @RoundResult  = 0
                               , @Date         = @TransDate
                               , @TRate        = @BrokerageExchRate   OUTPUT
                               , @Infobar      = @Infobar OUTPUT
                               , @Amount1      = 1
                               , @Result1      = null
                               , @Site         = @ParmsSite
           , @DomCurrCode  = @CurrparmsCurrCode

               IF @Severity <> 0
                  GOTO EOF
            END

            IF @FixedRate <> 0 and @VendCurrCode = @InsuranceCurrCode
               SET @InsuranceExchRate = @PoExchRate
            ELSE if @CurrparmsCurrCode = @InsuranceCurrCode
               set @InsuranceExchRate = 1
            else
            BEGIN
               SET @InsuranceExchRate = NULL
               EXEC @Severity = dbo.CurrCnvtSp
                                @CurrCode     = @InsuranceCurrCode
                              , @FromDomestic = 0
                              , @UseBuyRate   = 1
                              , @RoundResult  = 0
                              , @Date         = @TransDate
                              , @TRate        = @InsuranceExchRate OUTPUT
                              , @Infobar      = @Infobar OUTPUT
                              , @Amount1      = 1
                              , @Result1      = null
                              , @Site         = @ParmsSite
                              , @DomCurrCode  = @CurrparmsCurrCode

               IF @Severity <> 0
                  GOTO EOF
            END

            IF @FixedRate <> 0 and @VendCurrCode = @LocFrtCurrCode
               SET @LocFrtExchRate = @PoExchRate
            ELSE if @CurrparmsCurrCode = @LocFrtCurrCode
               set @LocFrtExchRate = 1
            else
            BEGIN
               SET @LocFrtExchRate = NULL
               EXEC @Severity = dbo.CurrCnvtSp
                                @CurrCode     = @LocFrtCurrCode
                              , @FromDomestic = 0
                              , @UseBuyRate   = 1
                              , @RoundResult  = 0
                              , @Date         = @TransDate
                              , @TRate        = @LocFrtExchRate   OUTPUT
                              , @Infobar      = @Infobar OUTPUT
                              , @Amount1      = 1
                              , @Result1      = null
                              , @Site         = @ParmsSite
                              , @DomCurrCode  = @CurrparmsCurrCode

               IF @Severity <> 0
                  GOTO EOF
            END
         END

         EXEC @Severity = dbo.ReceiveISp
              @Type                 = 'PO'
            , @TId                  = @TId
            , @TAdjQty              = @AdjQty
            , @Whse                 = @PoitemWhse
            , @Item2                = @Item
            , @Loc                  = @Loc
            , @Lot                  = @Lot
            , @TtRate               = @ExchRate
            , @DMaterial            = @DMaterial
            , @DDuty                = @DDuty
            , @DFreight             = @DFreight
            , @DBrokerage           = @DBrokerage

            , @DInsurance           = @DInsurance
            , @DLocFrt              = @DLocFrt

            , @VendNum              = @VendNum
            , @TTransDate           = @TransDate
            , @PMatltranRowPointer  = @MatltranRowPointer
            , @PPoitemRowPointer    = @PoitemRowPointer
            , @Return               = @Return
            , @TQty                 = @QtyToReceive
            , @TMaterial            = @Material
            , @TDuty                = @Duty
            , @TFreight             = @Freight
            , @TBrokerage           = @Brokerage

            , @TInsurance           = @Insurance
            , @TLocFrt              = @LocFrt
            , @DutyCurrCode         = @DutyCurrCode
            , @FreightCurrCode      = @FreightCurrCode
            , @BrokerageCurrCode    = @BrokCurrCode
            , @InsuranceCurrCode    = @InsuranceCurrCode
            , @LocFrtCurrCode       = @LocFrtCurrCode
            , @DutyExchRate         = @DutyExchRate
            , @FreightExchRate      = @FreightExchRate
            , @BrokerageExchRate    = @BrokerageExchRate
            , @InsuranceExchRate    = @InsuranceExchRate
            , @LocFrtExchRate       = @LocFrtExchRate

            , @ControlPrefix        = @ControlPrefix
            , @ControlSite          = @ControlSite
            , @ControlYear          = @ControlYear
            , @ControlPeriod        = @ControlPeriod
            , @ControlNumber        = @ControlNumber
            , @Infobar              = @Infobar OUTPUT
            , @DutyVendNum          = @DutyVendNum
            , @FreightVendNum       = @FreightVendNum
            , @BrokerageVendNum     = @BrokerageVendNum
            , @InsuranceVendNum     = @InsuranceVendNum
            , @LocFrtVendNum        = @LocFrtVendNum

         IF @Severity > 0
            GOTO EOF

         update buf
         set voucher_cost = poitem.voucher_cost
         from @poitems as buf
            inner join poitem on
               poitem.RowPointer = buf.RowPointer

         if @Return = 1
            set @QtyToReceive = - @QtyToReceive

        /* itemloc.unit-cost updated above for method "S" types */

        /* Let ItemLocDeleteSp check deletability!  SLP formerly said:
           IF itemloc.qty_on_hand = 0 OR (@LotTracked <> 0 AND lot_loc.qty_on_hand = 0)
        */
        /* Delete the itemloc if it's not the last itemloc with a
           loc-type = "S" for that whse and item.
        */

        EXEC @Severity = dbo.ItemLocDeleteSp   @Whse     = @Whse
                                         , @Item     = @Item
                                         , @Loc      = @Loc
                                         , @Infobar  = @Infobar  OUTPUT

        IF @Severity > 0
           GOTO EOF

        IF @LotTracked <> 0 OR @SerialTracked <> 0 OR @ItemTaxFreeMatl <> 0 OR (@ItemTaxedMatl = 1 AND @MexicanCountryPackOn = 1)
        BEGIN
           DECLARE tmp_ser_crs CURSOR LOCAL FORWARD_ONLY STATIC FOR
           SELECT
                tmp_ser.ser_num
              , tmp_ser.manufactured_date
              , tmp_ser.exp_date
              , tmp_ser.trx_restrict_code
              , tmp_ser.rowpointer
           FROM tmp_ser with (index=IX_tmp_ser_SessionID)
           WHERE tmp_ser.SessionID = @SessionID
              AND tmp_ser.ref_str = @WorkKey

           OPEN tmp_ser_crs

            IF @SerialTracked = 1 AND abs(@QtyToReceive) != @@cursor_rows
            BEGIN
               EXEC @Severity = dbo.MsgAppSp
                 @Infobar OUTPUT
               , 'E=Msg'
               , '@!IncorrectNumberOfSerialNumbers'
               exec @Severity = dbo.MsgAppSp
                 @Infobar OUTPUT
               , 'E=IsCompare3'
               , '@serial'
               , @@cursor_rows
               , '@poitem'
               , '@poitem.po_num'
               , @PoNum
               , '@poitem.po_line'
               , @PoLine
               , '@poitem.po_release'
               , @PoRelease
               exec @Severity = dbo.MsgAppSp
                 @Infobar OUTPUT
               , 'E=IsCompare'
               , '@poitem.qty_received'
               , @QtyToReceive
               GOTO EOF
            END
            
            IF @LotTracked = 1 AND 
                (@ItemTaxFreeMatl = 1 OR (@ItemTaxedMatl = 1 AND @MexicanCountryPackOn = 1)) AND 
                @Lot IS NOT NULL AND 
                @ImportDocId IS NOT NULL 
            BEGIN
                UPDATE lot SET import_doc_id = @ImportDocId WHERE lot = @Lot 
            END

            WHILE 1 = 1
            BEGIN
               FETCH tmp_ser_crs INTO
                     @TmpSerSerNum
                   , @TmpSerManufacturedDate
                   , @TmpSerExpDate
                   , @TmpSerTrxRestrictCode
                   , @TmpSerRowpointer

               IF @@fetch_status <> 0
                  BREAK

               DECLARE @Count int
               SET @SerialTrxRestrictCode = NULL
               SELECT
                   @SerialRowpointer         = serial.rowpointer
                 , @SerialStat               = serial.stat
                 , @SerialSerNum             = serial.ser_num
                 , @SerialItem               = serial.item
                 , @SerialCreateDate         = serial.create_date
                 , @SerialPurgeDate          = serial.purge_date
                 , @SerialExpDate            = serial.exp_date
                 , @SerialManufacturedDate   = serial.manufactured_date
                 , @SerialTrxRestrictCode    = serial.trx_restrict_code
                 , @SerialRefType            = serial.ref_type
                 , @SerialRef_Num            = serial.ref_num
                 , @SerialRefLine            = serial.ref_line
                 , @SerialRefRelease         = serial.ref_release
              FROM serial
              WHERE
                 serial.ser_num = @TmpSerSerNum AND
                 serial.item = @Item

              SET @Count = @@rowcount

              IF @Count<>0 and @SerialStat NOT IN ('O','N','P') and @QtyToReceive > 0
              BEGIN
                  SET @MsgParm1 = '@:SerialStatus:' + @SerialStat

                  EXEC @MsgSeverity = dbo.MsgAppSp @Infobar OUTPUT, 'E=Exist2'
                  , '@serial', '@serial.ser_num', @TmpSerSerNum, '@serial.stat', @MsgParm1

                  IF @MsgSeverity >= ISNULL(@Severity, 0)
                     SET @Severity = @MsgSeverity

                  GOTO EOF
              END
              IF @Count <> 1
                 SET @SerialRowpointer = NULL

              IF (@SerialRowpointer IS NOT NULL)
              BEGIN
			         IF @PoitemPreassignSerials = 1
				        SELECT TOP 1 @SerialRefType = mt.ref_type,
							         @SerialRef_Num = mt.ref_num,
							         @SerialRefLine = mt.ref_line_suf,
							         @SerialRefRelease = mt.ref_release
				        FROM ser_track AS st,
					         matltrack AS mt
				        WHERE st.ser_num = @TmpSerSerNum AND mt.item = @Item AND mt.track_num =
						      st.track_num AND mt.track_type NOT IN ('I', 'M')
				        ORDER BY st.track_num DESC

                 SET @SerialStat      =
                    CASE WHEN @QtyToReceive <= 0
                       THEN
                          CASE WHEN @PoitemPreassignSerials = 1 AND @SerialRefType = 'P'
                          AND @SerialRef_Num = @PoNum AND @SerialRefLine = @PoLine AND ISNULL(@SerialRefRelease, 0) = ISNULL(@PoRelease, 0)
                             THEN 'P'  -- Preassigned
                             ELSE 'N'
                          END
                       ELSE 'I'
                    END
                 SET @SerialLot              = @Lot
                 SET @SerialLoc              = @Loc
                 SET @SerialWhse             = @PoitemWhse
                 SET @SerialGrnNum           = @GrnNum
                 SET @SerialGrnLine          = @GrnLine
                 SET @SerialVendNum          = @VendNum
                 SET @SerialManufacturedDate = COALESCE(@TmpSerManufacturedDate, @SerialManufacturedDate, @Today)
                 SET @SerialExpDate          = COALESCE(@TmpSerExpDate, @SerialExpDate, @SerialManufacturedDate + @ShelfLife)
                 SET @SerialTrxRestrictCode  = COALESCE(@TmpSerTrxRestrictCode, @SerialTrxRestrictCode)

                 UPDATE serial
                  SET stat = @SerialStat
                     , lot = @SerialLot
                     , loc = @SerialLoc
                     , whse = @SerialWhse
                     , grn_num = @SerialGrnNum
                     , grn_line = @SerialGrnLine
                     , vend_num = @SerialVendNum
                     , manufactured_date = @SerialManufacturedDate
                     , exp_date = @SerialExpDate
                     , trx_restrict_code = @SerialTrxRestrictCode
                     , import_doc_id = @ImportDocId
                     , item = @Item
                     , inv_num = '0'
                     , rsvd_num = NULL
                     , trans_num = NULL
                     , trn_num = NULL
                     , trn_line = 0
                     , ref_type = CASE WHEN @SerialStat = 'P' THEN @SerialRefType ELSE 'O' END
                     , ref_num = CASE WHEN @SerialStat = 'P' THEN @SerialRef_Num ELSE NULL END
                     , ref_line = CASE WHEN @SerialStat = 'P' THEN @SerialRefLine ELSE 0 END
                     , ref_release = CASE WHEN @SerialStat = 'P' THEN ISNULL(@SerialRefRelease, 0) ELSE 0 END
                     , ship_date = NULL
                     , date_seq = 0
                     , do_num = NULL
                     , do_line = 0
                     , do_seq = 0
                  WHERE rowpointer = @SerialRowpointer
              END
              ELSE
              BEGIN
                 SET @SerialRowpointer       = newid()
                 SET @SerialSerNum           = @TmpSerSerNum
                 SET @SerialWhse             = @PoitemWhse
                 SET @SerialItem             = @Item
                 SET @SerialLot              = @Lot
                 SET @SerialLoc              = @Loc
                 SET @SerialCreateDate       = @Today
                 SET @SerialPurgeDate        = @Today + @RetentionDays
                 SET @SerialManufacturedDate = ISNULL(@TmpSerManufacturedDate, @Today)
                 SET @SerialExpDate          = COALESCE(@TmpSerExpDate, @SerialManufacturedDate + @ShelfLife)
                 SET @SerialTrxRestrictCode  = COALESCE(@TmpSerTrxRestrictCode, @SerialTrxRestrictCode)

                 If @ItemReservable = 1 And @PoitemRefType = 'O' and @PoitemRefNum IS NOT NULL And @PoitemRefNum <> '' And @PoitemRefLineSuf > 0
                 begin
                    SET @SerialRefType      = @PoitemRefType
                    SET @SerialRef_Num      = @PoitemRefNum
                    SET @SerialRefLine      = @PoitemRefLineSuf
                    SET @SerialRefRelease   = @PoitemRefRelease
                    SET @SerialStat         =  CASE WHEN @QtyToReceive <= 0  THEN 'N' ELSE 'R' END
                 end
                 ELSE
                 BEGIN
                   SET @SerialStat         =  CASE WHEN @QtyToReceive <= 0  THEN  'N' ELSE 'I' END
                   SET @SerialRefType      = NULL
                   SET @SerialRef_Num      = NULL
                   SET @SerialRefLine      = NULL
                   SET @SerialRefRelease   = NULL
                 END

                 SET @SerialGrnNum       = @GrnNum
                 SET @SerialGrnLine      = @GrnLine
                 SET @SerialVendNum      = @VendNum

                 INSERT INTO serial   (    rowpointer
                                         , ser_num
                                         , ref_type
                                         , ref_num
                                         , ref_line
                                         , ref_release
                                         , whse
                                         , item
                                         , lot
                                         , loc
                                         , create_date
                                         , purge_date
                                         , exp_date
                                         , stat
                                         , grn_num
                                         , grn_line
                                         , vend_num
                                         , import_doc_id
                                         , container_num
                                         , manufactured_date
                                         , trx_restrict_code
                               )
                 VALUES   (    @SerialRowpointer
                             , @SerialSerNum
                             , @SerialRefType
                             , @SerialRef_Num
                             , @SerialRefLine
                             , @SerialRefRelease
                             , @SerialWhse
                             , @SerialItem
                             , @SerialLot
                             , @SerialLoc
                             , @SerialCreateDate
                             , @SerialPurgeDate
                             , @SerialExpDate
                             , @SerialStat
                             , @SerialGrnNum
                             , @SerialGrnLine
                             , @SerialVendNum
                             , @ImportDocId
                             , @ContainerNum
                             , @SerialManufacturedDate
                             , @SerialTrxRestrictCode
                          )

              END
              -- tmp_ser Records deleted below, after TrackSp uses them
           END
           CLOSE       tmp_ser_crs
           DEALLOCATE  tmp_ser_crs

           DECLARE
                @MatltrackTrackType   TrackTypeType
              , @MatltrackTrackNum    MatlTransNumType

           SET @MatltrackTrackType =  CASE
                                         WHEN @Return = 0
                                            THEN
                                               CASE
                                                  WHEN @QtyToReceive < 0
                                                     THEN
                                                        'W'
                                                  ELSE
                                                     'R'
                                               END
                                         ELSE
                                            CASE
                                               WHEN @QtyToReceive < 0
                                                  THEN
                                                     'R'
                                               ELSE
                                               'W'
                                            END
                                      END

           -- TrackSp needs the tmp_ser records AND the new serial records (for foreign-key constraint)

          IF (@ItemTaxFreeMatl = 1 OR (@ItemTaxedMatl = 1 AND @MexicanCountryPackOn = 1)) AND @ImportDocId IS NOT NULL
           begin

            EXEC @Severity = dbo.TaxFreeImportItemAddSp
              @ImportDocId = @ImportDocId
             ,@Item = @Item
             ,@Whse = @Whse
             ,@Loc  = @Loc
             ,@Lot  = @Lot
             ,@Qty  = @QtyToReceive
             ,@Infobar = @Infobar OUTPUT
             IF @Severity > 0 GoTo EOF
           end

           EXEC dbo.TrackSp     @Item = @Item
                          , @TrackType   = @MatltrackTrackType
                          , @Loc         = @Loc
                          , @Lot         = @Lot
                          , @Date        = @TransDate
                          , @DateSeq     = 0
                          , @Qty         = @MatltranQty
                          , @RefType     = 'P'
                          , @RefNum      = @PoNum
                          , @RefLineSuf  = @PoLine
                          , @RefRelease  = @ThisPoRelease
                          , @CustNum     = NULL
                          , @VendNum     = @VendNum
                          , @TrackLink   = 0
                          , @Whse        = @PoitemWhse
                          , @WorkKey     = @WorkKey
                          , @TrackNum    = @MatltrackTrackNum    OUTPUT
                          , @ImportDocId = @ImportDocId
      , @SkipMatlTrack = 0
        END   /* IF @LotTracked <> 0 OR @SerialTracked <> 0 */
     END   /* IF @HaveItem <> 0 */
     ELSE
     BEGIN
        /* MORE COSTING - NON-INV ITEMS */

        DECLARE
             @MatltranAmt##1       AmountType
           , @MatltranAcct##1      AcctType
           , @MatltranAcctUnit1##1 UnitCode1Type
           , @MatltranAcctUnit2##1 UnitCode2Type
           , @MatltranAcctUnit3##1 UnitCode3Type
           , @MatltranAcctUnit4##1 UnitCode4Type
           , @MatltranAmt##2       AmountType
           , @MatltranAcct##2      AcctType
           , @MatltranAcctUnit1##2 UnitCode1Type
           , @MatltranAcctUnit2##2 UnitCode2Type
           , @MatltranAcctUnit3##2 UnitCode3Type
           , @MatltranAcctUnit4##2 UnitCode4Type
           , @TotMatl              AmountType
           , @TotPost              AmountType

        IF @AdjQty > 0 AND @Return = 0
        BEGIN
           SET @TotMatl = round(@DMaterial * @AdjQty, @DomCurrPlaces)
           SET @TotPost = round(@DCost * @AdjQty, @DomCurrPlaces)
        END
        ELSE
        BEGIN
           SET @ItemNotNull = ISNULL(@Item, '')
           SELECT @TotMatl = ROUND((SUM(matltran_amt.amt) * @AdjQty) / SUM(matltran.qty), @DomCurrPlaces)
           FROM matltran
              INNER JOIN matltran_amt
              ON matltran_amt.trans_num = matltran.trans_num
              AND matltran_amt.trans_seq = ( SELECT TOP 1 trans_seq 
                                             FROM matltran_amt
                                             WHERE matltran_amt.trans_num = matltran.trans_num
                                             AND matltran_amt.acct = @VoucherAcct
                                             ORDER BY matltran_amt.trans_seq )
           WHERE (matltran.item = @Item OR (matltran.item IS NULL AND @ItemNotNull =''))
           AND matltran.ref_type = 'P'
           AND CHARINDEX(matltran.trans_type, 'RW') <> 0
           AND matltran.ref_num = @PoNum
           AND matltran.ref_line_suf = @PoLine
           AND matltran.ref_release = @ThisPoRelease
           AND matltran_amt.acct = @VoucherAcct

           SET @TotMatl = -1 * ISNULL(@TotMatl, 0)
           SET @DDuty = -1 * ISNULL(@DDuty, 0)
           SET @DFreight = -1 * ISNULL(@DFreight, 0)
           SET @DBrokerage = -1 * ISNULL(@DBrokerage, 0)
           SET @DInsurance = -1 * ISNULL(@DInsurance, 0)
           SET @DLocFrt = -1 * ISNULL(@DLocFrt, 0)

           SET @TotPost = @TotMatl + ROUND((@DDuty + @DFreight + @DBrokerage + @DInsurance + @DLocFrt) * (- @AdjQty), @DomCurrPlaces)
        END

        if @ParmsPostJour = 1
        and ( @TotMatl <> 0 or @TotPost <> 0 )
        begin
           set @ControlSite = @ParmsSite
           exec @Severity = dbo.NextControlNumberSp
                 @JournalId = @TId
               , @TransDate = @TransDate
               , @ControlPrefix = @ControlPrefix output
               , @ControlSite = @ControlSite output
               , @ControlYear = @ControlYear output
               , @ControlPeriod = @ControlPeriod output
               , @ControlNumber = @ControlNumber output
               , @Infobar = @Infobar OUTPUT

                IF @Severity <> 0
                GOTO EOF
        end

        EXEC dbo.PoapGvSp    @PoNum       = @PoNum
                       , @PoLine      = @PoLine
                       , @PoRelease   = @ThisPoRelease
                       , @Type        = @MatltranTransType
                       , @PostDate    = @TransDate
                       , @QtyReceived = @PoapQtyReceived
                       , @QtyReturned = @PoapQtyReturned
                       , @ItemCost    = @PoapItemCost
                       , @ExchRate    = @AvgExchRate
                       , @GrnNum      = @GrnNum
                       , @PackNum     = @PackNum
                       , @DateSeq     = null
                       , @Infobar     = @Infobar           OUTPUT

        IF @AdjQty < 0 AND @Return = 0
           UPDATE @poitems
           SET stat = 'O'
           WHERE RowPointer = @PoitemRowPointer
            and stat != 'O'

        IF @ParmsAnalyticalLedger <> 0
        BEGIN
           SET @MatltranAcct##1       = @AnaInvAcct
           SET @MatltranAcctUnit1##1  = @AnaInvAcctUnit1
           SET @MatltranAcctUnit2##1  = @AnaInvAcctUnit2
           SET @MatltranAcctUnit3##1  = @AnaInvAcctUnit3
           SET @MatltranAcctUnit4##1  = @AnaInvAcctUnit4
        END
        ELSE
        BEGIN
           SET @MatltranAcct##1       = @PoitemNonInvAcct
           SET @MatltranAcctUnit1##1  = @PoitemNonInvAcctUnit1
           SET @MatltranAcctUnit2##1  = @PoitemNonInvAcctUnit2
           SET @MatltranAcctUnit3##1  = @PoitemNonInvAcctUnit3
           SET @MatltranAcctUnit4##1  = @PoitemNonInvAcctUnit4
        END

        UPDATE @poitems
        SET voucher_cost = voucher_cost + @TotMatl
        WHERE RowPointer = @PoitemRowPointer

        SET @MatltranAmt##1        = @TotPost
        SET @MatltranAcct##2       = @VoucherAcct
        SET @MatltranAcctUnit1##2  = @VoucherAcctUnit1
        SET @MatltranAcctUnit2##2  = @VoucherAcctUnit2
        SET @MatltranAcctUnit3##2  = @VoucherAcctUnit3
        SET @MatltranAcctUnit4##2  = @VoucherAcctUnit4
        SET @MatltranAmt##2        = - @TotMatl

        INSERT matltran_amt  (    trans_num
                                , trans_seq
                                , matltran.acct
                                , matltran.acct_unit1
                                , matltran.acct_unit2
                                , matltran.acct_unit3
                                , matltran.acct_unit4
                                , matltran.amt
                             )
        VALUES   (    @MatltranTransNum
                    , dbo.NextMatltranAmtSeq(@MatltranTransNum)
                    , @MatltranAcct##1
                    , @MatltranAcctUnit1##1
                    , @MatltranAcctUnit2##1
                    , @MatltranAcctUnit3##1
                    , @MatltranAcctUnit4##1
                    , @MatltranAmt##1
                 )

        INSERT matltran_amt  (    trans_num
                                , trans_seq
                                , matltran.acct
                                , matltran.acct_unit1
                                , matltran.acct_unit2
                                , matltran.acct_unit3
                                , matltran.acct_unit4
                                , matltran.amt
                             )
        VALUES   (    @MatltranTransNum
                    , dbo.NextMatltranAmtSeq(@MatltranTransNum)
                    , @MatltranAcct##2
                    , @MatltranAcctUnit1##2
                    , @MatltranAcctUnit2##2
                    , @MatltranAcctUnit3##2
                    , @MatltranAcctUnit4##2
                    , @MatltranAmt##2
                 )

        IF @ParmsPostJour <> 0
        BEGIN
           /* eventually, these references should be changed to something
            * more meaningful.
           */
           DECLARE
              @JournalRefPrefix ReferenceType

           SET @JournalRefPrefix = 'INV PNI '

           /* DR Non-inv-acct Account */

           DECLARE
                @ForMaterial CostPrcType
              , @ForTotPost  CostPrcType

           IF @AdjQty > 0 AND @Return = 0
           BEGIN
              SET @ForMaterial = @Material * @AdjQty
              SET @ForTotPost  = @PoitemItemCost * @AdjQty
           END
           ELSE
           BEGIN
               IF @QtyToReceive < 0 OR @Return <> 0
                  SET @ExchRate = @AvgExchRate
              EXEC @Severity = dbo.CurrCnvtSp     @CurrCode       = @PoCurrCode
                                , @FromDomestic   = 1
      , @UseBuyRate     = 1
                                , @RoundResult    = 1
                                , @Date           = @TransDate
                                , @TRate          = @ExchRate       OUTPUT
                                , @Infobar        = @Infobar OUTPUT
                                , @Amount1        = @TotMatl
                                , @Result1        = @ForMaterial    OUTPUT
                                , @Amount2        = @MatltranAmt##1
                                , @Result2        = @ForTotPost     OUTPUT
                                 , @Site = @ParmsSite
                                 , @DomCurrCode = @CurrparmsCurrCode

               IF @Severity <> 0
                  GOTO EOF
           END

           DECLARE
              @AmountPosted  AmtTotType

           SET @AmountPosted = round(@MatltranAmt##1, @DomCurrPlaces)
           SET @TotMatl      = - @TotMatl
           SET @ForMaterial  = - @ForMaterial

           DECLARE
                @AcctLabel   LangLabelType
              , @ProcName    sysname

           SET @AcctLabel =  CASE
                                WHEN @ParmsAnalyticalLedger <> 0
                                   THEN
                                      '@poparms.ana_inv_acct'
                                ELSE
                                   '@poitem.non_inv_acct'
                             END

           -- Name of current procedure
           SET @ProcName = OBJECT_NAME(@@PROCID)

           EXEC @Severity = dbo.InvJourSp   @JournalId      = @TId
                                      , @acct           = @MatltranAcct##1
                                      , @acct_unit1     = @MatltranAcctUnit1##1
                                      , @acct_unit2     = @MatltranAcctUnit2##1
                                      , @acct_unit3     = @MatltranAcctUnit3##1
                                      , @acct_unit4     = @MatltranAcctUnit4##1
                                      , @amount         = @MatltranAmt##1
                                      , @caller         = @ProcName
                                      , @occur          = 'DR-inv'
                                      , @ref_type       = 'P'
                                      , @ref_num        = @PoNum
                                      , @ref_line_suf   = @PoLine
                                      , @ref_release    = @ThisPoRelease
                                      , @ref            = @JournalRefPrefix
                                      , @trans_date     = @TransDate
                                      , @trans_num      = @MatltranTransNum
                                      , @vend_num       = @VendNum
                                      , @acct_label     = @AcctLabel
                                      , @curr_code      = @PoCurrCode
                                      , @for_amount     = @ForTotPost
                                      , @exch_rate      = @ExchRate
                                       , @ParmsPostJour = @ParmsPostJour
                                       , @ControlPrefix = @ControlPrefix
                                       , @ControlSite = @ControlSite
                                       , @ControlYear = @ControlYear
                                       , @ControlPeriod = @ControlPeriod
                                       , @ControlNumber = @ControlNumber
                                      , @Infobar        = @Infobar              OUTPUT

           IF @Severity > 0
              GOTO EOF

           /* CR Voucher Account */

           SET @AmountPosted = @AmountPosted + @TotMatl

           EXEC @Severity = dbo.InvJourSp   @JournalId      = @TId
                                      , @acct           = @MatltranAcct##2
                                      , @acct_unit1     = @MatltranAcctUnit1##2
         , @acct_unit2     = @MatltranAcctUnit2##2
                                      , @acct_unit3     = @MatltranAcctUnit3##2
                                      , @acct_unit4     = @MatltranAcctUnit4##2
                                      , @amount         = @TotMatl
                                      , @caller         = @ProcName
                                      , @occur          = 'CR-Voucher'
                                      , @ref_type       = 'P'
                                      , @ref_num        = @PoNum
                                      , @ref_line_suf   = @PoLine
                                      , @ref_release    = @ThisPoRelease
                                      , @ref            = @JournalRefPrefix
                                      , @trans_date     = @TransDate
                                      , @trans_num      = @MatltranTransNum
                                      , @vend_num       = @VendNum
                                      , @acct_label     = @AcctLabel
                                      , @curr_code      = @PoCurrCode
                                      , @for_amount     = @ForMaterial
                                      , @exch_rate      = @ExchRate
                                       , @ParmsPostJour = @ParmsPostJour
                                       , @ControlPrefix = @ControlPrefix
                                       , @ControlSite = @ControlSite
                                       , @ControlYear = @ControlYear
                                       , @ControlPeriod = @ControlPeriod
                                       , @ControlNumber = @ControlNumber
                                      , @Infobar        = @Infobar              OUTPUT

           IF @Severity > 0
              GOTO EOF

           EXEC @Severity = dbo.ReceivingTrxLCSp     @Mode              = 'P'
                                               , @MatltranTransNum  = @MatltranTransNum
                                               , @Num               = @PoNum
                                               , @Line              = @PoLine
                                               , @Release           = @ThisPoRelease
                                               , @Reference         = @JournalRefPrefix
                                               , @TransDate         = @TransDate
                                               , @Return            = @Return
                                               , @Qty               = @QtyToReceive
                                               , @Material          = @Material
                                               , @Duty              = @Duty
                                               , @Freight           = @Freight
                                               , @Brokerage         = @Brokerage
                                               , @Insurance         = @Insurance
                                               , @LocFrt            = @LocFrt
                      , @DutyCurrCode        = @DutyCurrCode
                      , @FreightCurrCode   = @FreightCurrCode
                      , @BrokerageCurrCode = @BrokCurrCode
                      , @InsuranceCurrCode = @InsuranceCurrCode
                      , @LocFrtCurrCode    = @LocFrtCurrCode
                      , @DutyExchRate        = @DutyExchRate
                      , @FreightExchRate   = @FreightExchRate
                      , @BrokerageExchRate = @BrokerageExchRate
                      , @InsuranceExchRate = @InsuranceExchRate
                      , @LocFrtExchRate    = @LocFrtExchRate

                                               , @AmountPosted      = @AmountPosted
                                                , @ControlPrefix = @ControlPrefix
                                                , @ControlSite = @ControlSite
 , @ControlYear = @ControlYear
                                                , @ControlPeriod = @ControlPeriod
                                                , @ControlNumber = @ControlNumber
                                               , @Infobar           = @Infobar           OUTPUT
            , @DutyVendNum = @DutyVendNum
            , @FreightVendNum = @FreightVendNum
            , @BrokerageVendNum = @BrokerageVendNum
            , @InsuranceVendNum = @InsuranceVendNum
            , @LocFrtVendNum = @LocFrtVendNum

           IF @Severity > 0
              GOTO EOF
        END   /* IF @PostJour <> 0 */
     END   /* ELSE @HaveItem = 0 */

     DECLARE
        @NewPoitemQtyReceived   QtyUnitType
      , @OrgPOReceived          QtyUnitType
     SELECT
         @NewPoitemQtyReceived = poitem.qty_received
        ,@OrgPOReceived        = poitem.qty_received
      FROM @poitems as poitem
     WHERE poitem.RowPointer = @PoitemRowPointer

     SET @NewPoitemQtyReceived = @NewPoitemQtyReceived + @AdjQty

     UPDATE @poitems
      SET qty_received = @NewPoitemQtyReceived
     WHERE RowPointer = @PoitemRowPointer

     IF @NewPoitemQtyReceived < 0
     BEGIN
        -- Workaround Brain-Dead SQL Limitation:
        DECLARE
           @NegativePoitemQtyReceived QtyUnitType

        SET @NegativePoitemQtyReceived = - @NewPoitemQtyReceived

        EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                                   , 'E=NoCompare<'
                                   , '@poitem.qty_received'
                                   , @NegativePoitemQtyReceived

        GOTO EOF
     END

     IF @Return <> 0
     BEGIN
        UPDATE @poitems
        SET qty_returned = qty_returned - @AdjQty
        WHERE RowPointer = @PoitemRowPointer

        UPDATE grn_line
        SET grn_line.qty_returned = grn_line.qty_returned - @AdjQty
        WHERE grn_line.RowPointer = @GrnLineRowPointer

        IF @PoitemStat = 'F' AND @PoitemQtyOrdered <> @NewPoitemQtyReceived
         BEGIN
           UPDATE @poitems
              SET stat = 'O'
           WHERE RowPointer = @PoitemRowPointer

           SET @PoitemStat = 'O'
        END
     END   /* IF @Return <> 0 */

     IF Round(@NewPoitemQtyReceived,@InvparmsPlacesQtyTot) >= Round(@PoitemQtyOrdered,@InvparmsPlacesQtyTot) AND @PoitemStat <> 'F'
     Begin
       IF @PoitemStat = 'O' AND (@ItemRowPointer IS NOT NULL) AND @Item IS NOT NULL
       and dbo.MaxQtySp(0.0, @PoitemQtyOrdered - @NewPoitemQtyReceived) != 0
          UPDATE itemwhse
          SET qty_ordered = qty_ordered - dbo.MaxQtySp(0.0, @PoitemQtyOrdered - @NewPoitemQtyReceived)
          WHERE itemwhse.item     = @Item
          AND itemwhse.whse = @PoitemWhse

       UPDATE @poitems
       SET stat = 'F'
       WHERE RowPointer = @PoitemRowPointer
     End
     IF @NewPoitemQtyReceived <= @PoitemQtyOrdered AND @PoitemStat <> 'F'
     Begin
        IF (@ItemRcvdUnderPoQtyTolerance is not null or @ItemRcvdUnderPoQtyTolerance <> 0)
        Begin
           If (@NewPoitemQtyReceived >=(@PoitemQtyOrdered - (@PoitemQtyOrdered*(@ItemRcvdUnderPoQtyTolerance/100.00))))
           Begin

             SET @SkipCalQtyOrdered = 0
             IF @PoitemStat = 'O' AND (@ItemRowPointer IS NOT NULL) AND @Item IS NOT NULL
             and dbo.MaxQtySp(0.0, @PoitemQtyOrdered - @NewPoitemQtyReceived) != 0
             BEGIN
                UPDATE itemwhse
                SET qty_ordered = qty_ordered - dbo.MaxQtySp(0.0, @PoitemQtyOrdered - @NewPoitemQtyReceived)
                WHERE itemwhse.item     = @Item
                AND itemwhse.whse = @PoitemWhse

                exec dbo.DefineVariableSp
                  @VariableName  = 'SkipCalQtyOrderedInPoitemTrg'
                , @VariableValue = '1'
                , @Infobar       = null
                SET @SkipCalQtyOrdered = 1
             END

             UPDATE @poitems
    SET stat = 'F'
             WHERE RowPointer = @PoitemRowPointer
           End
        End
     End

     /* Set last rcpt date based upon recept records */
     UPDATE @poitems
     SET rcvd_date = (  SELECT TOP 1
                          po_rcpt.rcvd_date
                       FROM po_rcpt
                       WHERE
                          po_rcpt.po_num          = @PoNum
                          AND po_rcpt.po_line     = @PoLine
                          AND po_rcpt.po_release  = @ThisPoRelease
                       ORDER BY
                          rcvd_date DESC)
     WHERE RowPointer = @PoitemRowPointer

      exec dbo.UndefineVariableSp
        @VariableName  = 'SkipSumPo'
      , @Infobar       = @Infobar OUTPUT

      update poitem
      set cons_num = buf.cons_num
      , unit_weight = buf.unit_weight
      , stat = buf.stat
      , rcvd_date = buf.rcvd_date
      , qty_received = buf.qty_received
      , qty_returned = buf.qty_returned
      , qty_rejected = buf.qty_rejected
      , export_value = buf.export_value
      , voucher_cost = buf.voucher_cost
      , item_cost = buf.item_cost
      , unit_mat_cost = buf.unit_mat_cost
      , unit_duty_cost = buf.unit_duty_cost
      , unit_freight_cost = buf.unit_freight_cost
      , unit_brokerage_cost = buf.unit_brokerage_cost
      , unit_insurance_cost = buf.unit_insurance_cost
      , unit_loc_frt_cost = buf.unit_loc_frt_cost
      , item_cost_conv = buf.item_cost_conv
      , unit_mat_cost_conv = buf.unit_mat_cost_conv
      , unit_duty_cost_conv = buf.unit_duty_cost_conv
      , unit_freight_cost_conv = buf.unit_freight_cost_conv
      , unit_brokerage_cost_conv = buf.unit_brokerage_cost_conv
      , unit_insurance_cost_conv = buf.unit_insurance_cost_conv
      , unit_loc_frt_cost_conv = buf.unit_loc_frt_cost_conv
      , manufacturer_id = buf.manufacturer_id
      , manufacturer_item = buf.manufacturer_item
      from @poitems as buf
         inner join poitem on
            poitem.RowPointer = buf.RowPointer

      IF @SkipCalQtyOrdered = 1
      BEGIN
         exec dbo.UndefineVariableSp
           @VariableName  = 'SkipCalQtyOrderedInPoitemTrg'
         , @Infobar       = null
         SET @SkipCalQtyOrdered = 0
      END
     /* POST COST VARIANCES */
     /*
      * If User has already [1] vouchered fewer units (at a different cost)
      * than have been received and then [2] Does a negative Receipt
      * on ALL the Unvouchered items, QTY RECEIVED would be Equal to QTY VOUCHERED.
      * Under this condition, cost variances must be posted to the PO DIST journal
      * at this time.
     */

     SET @TBalAdj = 0

     IF @QtyToReceive < 0
           AND @ParmsPostJour <> 0
           AND @NewPoitemQtyReceived = @PoitemQtyVoucher
           AND @VendNum IS NOT NULL
     BEGIN
        EXEC @Severity = dbo.PoReceivingTrxVariancesSp
             @PPoitemRowPointer = @PoitemRowPointer
           , @VendNum           = @VendNum
           , @PostDate          = @TransDate
           , @ExchRate          = @PoExchRate
           , @CurrCode          = @PoCurrCode
           , @ControlPrefix     = @ControlPrefix
           , @ControlSite       = @ControlSite
           , @ControlYear       = @ControlYear
           , @ControlPeriod     = @ControlPeriod
           , @ControlNumber     = @ControlNumber
           , @BalAdj            = @TBalAdj   OUTPUT
           , @Infobar           = @Infobar   OUTPUT
           , @DocumentNum       = @DocumentNum

        IF @Severity > 0
           GOTO EOF

        IF @TBalAdj <> 0
        BEGIN
           EXEC @Severity = dbo.PoapGvSp
                @PoNum        = @PoNum
              , @PoLine       = @PoLine
              , @PoRelease    = @ThisPoRelease
              , @Type         = 'F'
              , @PostDate     = @TransDate
              , @QtyVouchered = 0
              , @ItemCost     = @TBalAdj
              , @ExchRate     = @AvgExchRate
              , @Infobar      = @Infobar OUTPUT

           IF @Severity > 0
              GOTO EOF
        END /* IF @TBalAdj <> 0 */
     END

     /* former contents of po/po-t-p4.p follow: */
     IF @PoitemRefType = 'O'
     BEGIN
        DECLARE
             @CoitemRowPointer  RowPointerType
           , @CoitemUM          UMType
           , @CoitemQtyOrdered  QtyUnitNoNegType
           , @CoitemQtyShipped  QtyUnitNoNegType
           , @CoitemQtyReturned QtyUnitNoNegType
           , @CoitemQtyRsvd     QtyUnitType
           , @CoitemItem        ItemType
           , @CoitemStat CoitemStatusType
           , @CustNum           CustNumType
           , @CoStat            CoStatusType

        SELECT
             @CoitemRowPointer  = coitem.RowPointer
           , @CoitemUM          = coitem.u_m
           , @CoitemQtyOrdered  = coitem.qty_ordered
           , @CoitemQtyShipped  = coitem.qty_shipped
           , @CoitemQtyReturned = coitem.qty_returned
           , @CoitemQtyRsvd     = coitem.qty_rsvd
           , @CoitemItem        = coitem.item
           , @CoitemStat = coitem.stat
           , @CustNum           = co.cust_num
           , @CoStat            = co.stat
        FROM coitem
           INNER JOIN co
              ON co.co_num = coitem.co_num
           LEFT OUTER JOIN item WITH (READUNCOMMITTED)
              ON item.item = coitem.item
        WHERE
           coitem.co_num           = @PoitemRefNum
           AND coitem.co_line      = @PoitemRefLineSuf
           AND coitem.co_release   = @PoitemRefRelease
           AND coitem.ship_site    = @ParmsSite
           AND coitem.whse         = @PoitemWhse

        IF @CoitemRowPointer IS NOT NULL    -- AVAILABLE coitem
        BEGIN
           IF @Return = 0 AND @ItemReservable <> 0 AND @CoStat = 'O'
           BEGIN
              DECLARE
                 @CoitemConvFactor UMConvFactorType

              SET @CoitemConvFactor = 1

              IF @CoitemUM <> @ItemUM
                 EXEC dbo.GetUmCfSp   @CoitemUM
                                , @CoitemItem
                                , @CustNum
                                , 'C'
                                , @CoitemConvFactor  OUTPUT
                                , @Infobar -- Ignore error
                                 , @Site = @ParmsSite

              SET @AdjQty = dbo.MinQtySp(@AdjQty
                                        , @CoitemQtyOrdered
                                          - @CoitemQtyShipped
                                          + @CoitemQtyReturned
                                          - @CoitemQtyRsvd)

              DECLARE
                   @IgnoreRsvdNum  RsvdNumType
                 , @AddResvInfobar InfobarType
              set @AddResvInfobar = null
              IF @AdjQty > 0 AND ISNULL(@ContainerNum,'') = ''
                 EXEC dbo.AddResvSp   @Item        = @CoitemItem
                                , @Whse        = @PoitemWhse
                                , @RefNum      = @PoitemRefNum
                                , @RefLine     = @PoitemRefLineSuf
                                , @RefRelease  = @PoitemRefRelease
                                , @Loc         = @Loc
                                , @Lot         = @Lot
                                , @Qty         = @AdjQty
                                , @ConvFactor  = @CoitemConvFactor
                                , @UM          = @CoitemUM
                                , @AutoRsvd    = 0
                                , @ProgramName = @ProcName
                                , @RsvdNum     = @IgnoreRsvdNum     OUTPUT
                                , @Infobar     = @AddResvInfobar    OUTPUT
                                , @SessionID   = @SessionID
                                , @ImportDocId = @ImportDocId

              if @AddResvInfobar is not null
                 update serial
                 set stat = 'I'
                 from tmp_ser
                 where tmp_ser.SessionID = @SessionID
                 and tmp_ser.ref_str = @WorkKey
                 and tmp_ser.ser_num = serial.ser_num
                 and serial.item = @CoitemItem
              /* else if negative then reserved qty will be reduced, which we don't want */
           END   /* IF @Return = 0 AND @Reservable <> 0 AND @CoStat = 'O' */

           IF NOT (EXISTS(SELECT 1 FROM rsvd_inv
                           WHERE  rsvd_inv.ref_num = @PoitemRefNum
                           AND rsvd_inv.ref_line = @PoitemRefLineSuf
                           AND rsvd_inv.ref_release = @PoitemRefRelease)
           AND (@AdjQty < 0 OR @AddResvInfobar IS NOT NULL OR @Return <> 0))
           and @CoitemStat in ('P', 'O', 'F')
              UPDATE coitem
              SET coitem.qty_ready = dbo.MaxQtySp(0.0, coitem.qty_ready + @AdjQty)
              WHERE coitem.RowPointer = @CoitemRowPointer
        END   /* AVAILABLE coitem */
     END   /* IF @PoitemRefType = 'O' */
     if @SerialTracked <> 0
        DELETE tmp_ser
        WHERE tmp_ser.SessionID = @SessionID
        AND tmp_ser.ref_str = @WorkKey

     /* end po/po-t-p4.p */
  END   /* IF @QtyToReceive <> 0 */

  IF @PoType <> 'B' OR @PoRelease <> 0
     BREAK
END   /* WHILE @ReleaseQty <> 0 */

IF @QtyToReject <> 0
BEGIN
   DECLARE
   @NewPoitemQtyRejected   QtyUnitType

   UPDATE poitem
      SET @NewPoitemQtyRejected = poitem.qty_rejected = poitem.qty_rejected + @QtyToReject
   WHERE
     poitem.po_num           = @PoNum
     AND poitem.po_line      = @PoLine
     AND poitem.po_release   = @PoRelease

   IF @NewPoitemQtyRejected < 0
   BEGIN
      -- Workaround Brain-Dead SQL Limitation:
      DECLARE
      @NegativePoitemQtyRejected QtyUnitType

      SET @NegativePoitemQtyRejected = - @NewPoitemQtyRejected

      EXEC @Severity = dbo.MsgAppSp    @Infobar OUTPUT
                     , 'E=NoCompare<'
                     , '@poitem.qty_rejected'
                     , @NegativePoitemQtyRejected
      GOTO EOF
   END
END

IF ISNULL(@ContainerNum,'') <> ''
BEGIN
    -- Prevent receiving into container when inventory balance is negatvie
    EXEC @Severity = dbo.ValidateQtyForRcvIntoContainerSp
                      @PItem = @Item,
                      @PWhse = @Whse,
                      @PLoc = @Loc,
                      @PLot = @Lot,
                      @PSite = NULL,
                      @Infobar = @Infobar OUTPUT
    IF @Severity > 0
          GOTO EOF

    SET @ContainerItemRowPointer = NULL
    SELECT @ContainerItemRowPointer = container_item.RowPointer
          ,@ContainerItemQtyContained = container_item.qty_contained
    FROM container_item
    WHERE container_num = @ContainerNum
    AND item = @Item
    AND ISNULL(dbo.ExpandKyByType('LotType', lot), dbo.HighString('LotType')) = ISNULL(dbo.ExpandKyByType('LotType', @Lot), dbo.HighString('LotType'))

    IF @ContainerItemRowPointer IS NOT NULL
    BEGIN
       SET @ContainerItemQtyContained = @ContainerItemQtyContained + @QtyToReceive

       IF @ContainerItemQtyContained < 0
       BEGIN
          EXEC @Severity = dbo.MsgAppSp @Infobar OUTPUT, 'E=NoCompare<', '@container_item.qty_contained', '0'
          GOTO EOF
       END

       UPDATE container_item
       SET qty_contained = @ContainerItemQtyContained
       WHERE container_item.RowPointer = @ContainerItemRowPointer
    END
    ELSE
    BEGIN
       IF @QtyToReceive < 0
       BEGIN
          EXEC @Severity = dbo.MsgAppSp @Infobar OUTPUT, 'E=NoCompare<', '@container_item.qty_contained', '0'
          GOTO EOF
       END

       EXEC @Severity = dbo.ContainerItemAddSp
                      @Whse         = @Whse
                    , @Loc          = @Loc
                    , @Item         = @Item
                    , @Lot          = @Lot
                    , @QtyContained = @QtyToReceive
                    , @ContainerNum = @ContainerNum
                    , @RowPointer   = @ContainerItemRowPointer OUTPUT
                    , @Infobar      = @Infobar OUTPUT
       IF @Severity > 0
           GOTO EOF
    END
END

IF @GrnNum IS NOT NULL AND @NewGrnLine = 1
BEGIN
    SELECT
     @PoitemQtyOrdered = poitem.qty_ordered
    ,@PoitemQtyReceived = poitem.qty_received
    FROM @poitems as poitem
    WHERE poitem.RowPointer = @PoitemRowPointer

   SET @QtyShipped = @PoitemQtyOrdered - @OrgPOReceived
   IF @QtyShipped < 0 Set @QtyShipped = 0

    IF @ItemUM <> @PoitemUM
        SET @QtyShipped = dbo.UomConvQty (@QtyShipped, @ConvFactor, 'From Base')

    UPDATE grn_line
    SET qty_shipped_conv = @QtyShipped
    WHERE rowpointer = @GrnLineRowPointer
END

--Non-Inventory item
IF @HaveItem = 0
and @PoitemRefType = 'O'
BEGIN
   declare @NonInventoryItemUnitCost CostPrcType
   SET @PoitemRowPointer   = NULL
   SELECT @NonInventoryItemUnitCost =  poitem.item_cost,
          @PoitemRowPointer         =  poitem.RowPointer
   FROM poitem
      inner join coitem on
         coitem.co_num = poitem.ref_num
         AND coitem.co_line = poitem.ref_line_suf
         AND coitem.co_release = poitem.ref_release
         AND coitem.ref_type = 'P'
   WHERE poitem.po_num = @PoNum
   AND poitem.po_line = @PoLine
   AND poitem.po_release = @PoRelease
   AND poitem.ref_type = 'O'

   IF @PoitemRowPointer is not null
   BEGIN
      if @PoCurrCode <> @CurrparmsCurrCode
      begin
         SET @TRate = CASE WHEN @FixedRate = 1 THEN @PoExchRate ELSE NULL END
         EXEC @Severity = dbo.CurrCnvtSp
           @CurrCode     = @PoCurrCode
         , @FromDomestic = 0
         , @UseBuyRate   = 1
         , @RoundResult  = 0
         , @Date         = @TransDate
         , @TRate        = @TRate  OUTPUT
         , @Infobar      = @Infobar  OUTPUT
         , @Amount1      = @NonInventoryItemUnitCost
         , @Result1      = @NonInventoryItemUnitCost  OUTPUT
         , @Site         = @ParmsSite
         , @DomCurrCode  = @CurrparmsCurrCode

         IF @Severity <> 0
            GOTO EOF
      end
      UPDATE coitem
      SET cost = @NonInventoryItemUnitCost
      FROM poitem
      inner join coitem on
         coitem.co_num = poitem.ref_num
         AND coitem.co_line = poitem.ref_line_suf
         AND coitem.co_release = poitem.ref_release
         AND coitem.ref_type = 'P'
      WHERE poitem.RowPointer = @PoitemRowPointer
   END
END

IF @Severity = 0
  -- Get rid of that pre-message we put at the top
  SET @Infobar = NULL

EOF:
IF @Severity > 0
  EXEC dbo.POReceivingCleanupSp

IF @CallFrom = 'POReceivingListProcessSp'
BEGIN
   EXEC dbo.ClearSessionSp
      @ConnectionID = @ID
   , @Username = @Username
   , @Infobar = @Infobar OUTPUT
END

if @Severity > 0
   EXEC dbo.MsgAppSp   @Infobar OUTPUT
              , 'E=CmdFailed3'
              , '@%process'
              , '@poitem'
              , '@poitem.po_num'
              , @PoNum
              , '@poitem.po_line'
              , @PoLine
              , '@poitem.po_release'
              , @PoRelease

RETURN @Severity
