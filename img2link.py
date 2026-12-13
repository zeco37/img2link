"""Img2Link · Streamlit entry point."""
import streamlit as st
from suite import render


def connect():
    import boto3
    from botocore.config import Config
    bucket = st.secrets["S3_BUCKET"]
    client = boto3.client(
        "s3", region_name=st.secrets.get("S3_REGION", "eu-west-3"),
        aws_access_key_id=st.secrets["S3_ACCESS_KEY"],
        aws_secret_access_key=st.secrets["S3_SECRET_KEY"],
        config=Config(signature_version="s3v4"),
    )

    def upload(data, key, mime):
        client.put_object(Bucket=bucket, Key=key, Body=data, ContentType=mime)
        return f"https://static.ora.ma/{key}"
    return upload


render("Img2Link", connect)
