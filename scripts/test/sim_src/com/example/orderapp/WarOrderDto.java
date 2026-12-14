package com.example.orderapp;

/**
 * ModuleClassLoader ("deployment.order-app.war") によってロードされる WAR DTO クラス。
 */
public class WarOrderDto {
    public final String orderNo;
    public final byte[] documentBlob;

    public WarOrderDto(String orderNo, int blobBytes) {
        this.orderNo = orderNo;
        this.documentBlob = new byte[blobBytes];
        this.documentBlob[0] = (byte) (orderNo.length() & 0xFF);
    }
}
