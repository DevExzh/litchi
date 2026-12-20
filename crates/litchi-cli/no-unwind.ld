/* Fat LTO can retain unwind tables even with force-unwind-tables=no.
   Discard them at the final link of the panic=abort Linux CLI only. */
SECTIONS {
    /DISCARD/ : { *(.eh_frame .eh_frame_hdr) }
}
INSERT AFTER .text;
