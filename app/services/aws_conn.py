"""AWS boto3 connection utilities."""

import boto3
from botocore.exceptions import BotoCoreError, ClientError

from app.config import AWS_ACCESS_KEY_ID, AWS_SECRET_ACCESS_KEY, AWS_REGION, S3_BUCKET_NAME


def get_s3_client():
    """Create and return a boto3 S3 client."""
    return boto3.client(
        "s3",
        aws_access_key_id=AWS_ACCESS_KEY_ID,
        aws_secret_access_key=AWS_SECRET_ACCESS_KEY,
        region_name=AWS_REGION,
    )


def get_s3_resource():
    """Create and return a boto3 S3 resource."""
    return boto3.resource(
        "s3",
        aws_access_key_id=AWS_ACCESS_KEY_ID,
        aws_secret_access_key=AWS_SECRET_ACCESS_KEY,
        region_name=AWS_REGION,
    )


def upload_file_to_s3(file_path: str, object_key: str, bucket: str = S3_BUCKET_NAME) -> str:
    """Upload a file to S3 and return the object key."""
    client = get_s3_client()
    client.upload_file(file_path, bucket, object_key)
    return object_key


def download_file_from_s3(object_key: str, dest_path: str, bucket: str = S3_BUCKET_NAME) -> str:
    """Download a file from S3 to a local path."""
    client = get_s3_client()
    client.download_file(bucket, object_key, dest_path)
    return dest_path


def list_objects(prefix: str = "", bucket: str = S3_BUCKET_NAME) -> list[dict]:
    """List objects in an S3 bucket under the given prefix."""
    client = get_s3_client()
    response = client.list_objects_v2(Bucket=bucket, Prefix=prefix)
    return response.get("Contents", [])


def list_buckets() -> list[dict]:
    """List all S3 buckets accessible with the configured credentials."""
    client = get_s3_client()
    response = client.list_buckets()
    return response.get("Buckets", [])


print(list_buckets())