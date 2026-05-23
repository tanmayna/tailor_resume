"""Large explicit tool taxonomy for resume tailoring prompts.

This module separates tools into:
- open/general: open-source, community, language, or broadly portable tools
- vendor/platform: vendor-managed, proprietary, SaaS, cloud, or platform-specific tools

The sets are intentionally broad for data engineering, software engineering,
data platform engineering, and data architecture roles.
"""

from __future__ import annotations

import re


OPEN_GENERAL_TOOL_ALIASES: dict[str, tuple[str, ...]] = {
    "Python": ("python",),
    "Java": ("java",),
    "Scala": ("scala",),
    "SQL": ("sql",),
    "Bash": ("bash",),
    "Shell": ("shell", "shell scripting"),
    "Go": ("golang", "go language"),
    "Rust": ("rust",),
    "C": ("c language",),
    "C++": ("c++", "cpp"),
    "C#": ("c#",),
    "JavaScript": ("javascript",),
    "TypeScript": ("typescript",),
    "Kotlin": ("kotlin",),
    "Ruby": ("ruby",),
    "R": ("r language",),
    "Julia": ("julia",),
    "Node.js": ("node.js", "nodejs"),
    ".NET": (".net", "dotnet"),
    "ASP.NET Core": ("asp.net core", "asp net core"),
    "Spring Boot": ("spring boot",),
    "Django": ("django",),
    "Flask": ("flask",),
    "FastAPI": ("fastapi", "fast api"),
    "React": ("react",),
    "Angular": ("angular",),
    "Vue": ("vue", "vue.js"),
    "Next.js": ("next.js", "nextjs"),
    "GraphQL": ("graphql",),
    "gRPC": ("grpc",),
    "NumPy": ("numpy",),
    "pandas": ("pandas",),
    "scikit-learn": ("scikit-learn", "sklearn"),
    "PyTorch": ("pytorch",),
    "TensorFlow": ("tensorflow",),
    "Jupyter": ("jupyter", "jupyterlab", "jupyter lab", "jupyter notebook"),
    "Apache Spark": ("apache spark", "spark"),
    "PySpark": ("pyspark",),
    "Spark SQL": ("spark sql",),
    "Apache Hadoop": ("apache hadoop", "hadoop"),
    "HDFS": ("hdfs",),
    "YARN": ("yarn",),
    "Apache Hive": ("apache hive", "hive"),
    "Apache HBase": ("apache hbase", "hbase"),
    "Apache Pig": ("apache pig", "pig latin", "apache pig latin"),
    "Apache Sqoop": ("apache sqoop", "sqoop"),
    "Apache Flume": ("apache flume", "flume"),
    "Apache Oozie": ("apache oozie", "oozie"),
    "Apache Kafka": ("apache kafka", "kafka"),
    "Kafka Streams": ("kafka streams",),
    "Kafka Connect": ("kafka connect",),
    "Apache ZooKeeper": ("apache zookeeper", "zookeeper"),
    "Apache Flink": ("apache flink", "flink"),
    "Apache Beam": ("apache beam",),
    "Apache Storm": ("apache storm",),
    "Apache Samza": ("apache samza", "samza"),
    "Apache Airflow": ("apache airflow", "airflow"),
    "Apache NiFi": ("apache nifi", "nifi"),
    "Celery": ("celery",),
    "RabbitMQ": ("rabbitmq",),
    "Debezium": ("debezium",),
    "Trino": ("trino",),
    "Presto": ("presto", "prestodb", "presto db"),
    "DuckDB": ("duckdb",),
    "ClickHouse": ("clickhouse",),
    "Apache Pinot": ("apache pinot", "pinot"),
    "Apache Druid": ("apache druid", "druid"),
    "Apache Superset": ("apache superset", "superset"),
    "Apache Iceberg": ("apache iceberg", "iceberg"),
    "Apache Hudi": ("apache hudi", "hudi"),
    "Delta Lake": ("delta lake",),
    "Apache Parquet": ("apache parquet", "parquet"),
    "Apache ORC": ("apache orc", "orc"),
    "Apache Avro": ("apache avro", "avro"),
    "Apache Arrow": ("apache arrow", "arrow format"),
    "Apache Camel": ("apache camel",),
    "Apache Atlas": ("apache atlas", "atlas"),
    "dbt Core": ("dbt core",),
    "dbt": ("dbt",),
    "Great Expectations": ("great expectations",),
    "Soda Core": ("soda core",),
    "OpenLineage": ("openlineage", "open lineage"),
    "OpenMetadata": ("openmetadata", "open metadata"),
    "DataHub": ("datahub", "data hub"),
    "Amundsen": ("amundsen",),
    "Marquez": ("marquez",),
    "Feast": ("feast feature store",),
    "MLflow": ("mlflow",),
    "Kubeflow": ("kubeflow",),
    "Airbyte": ("airbyte",),
    "Dagster": ("dagster",),
    "Prefect": ("prefect",),
    "Meltano": ("meltano",),
    "Singer": ("singer taps", "singer targets", "singer sdk"),
    "LakeFS": ("lakefs", "lake fs"),
    "Project Nessie": ("project nessie", "nessie catalog", "nessie"),
    "OpenTelemetry": ("opentelemetry", "open telemetry"),
    "Prometheus": ("prometheus",),
    "Grafana": ("grafana",),
    "Loki": ("loki",),
    "Tempo": ("grafana tempo",),
    "Jaeger": ("jaeger",),
    "Fluentd": ("fluentd",),
    "Fluent Bit": ("fluent bit", "fluent-bit"),
    "OpenSearch": ("opensearch", "open search"),
    "Terraform": ("terraform",),
    "Terragrunt": ("terragrunt",),
    "Pulumi": ("pulumi",),
    "Ansible": ("ansible",),
    "Packer": ("packer",),
    "Helm": ("helm",),
    "Kustomize": ("kustomize",),
    "Argo CD": ("argo cd", "argocd"),
    "Argo Workflows": ("argo workflows",),
    "Argo Rollouts": ("argo rollouts",),
    "Flux": ("fluxcd", "flux cd"),
    "Docker": ("docker", "docker engine"),
    "Docker Compose": ("docker compose", "docker-compose"),
    "Kubernetes": ("kubernetes", "k8s"),
    "Istio": ("istio",),
    "NGINX": ("nginx",),
    "Linux": ("linux",),
    "Unix": ("unix",),
    "Git": ("git",),
    "Jenkins": ("jenkins",),
    "Maven": ("maven",),
    "Gradle": ("gradle",),
    "JUnit": ("junit",),
    "pytest": ("pytest",),
    "PostgreSQL": ("postgresql", "postgres"),
    "MySQL": ("mysql",),
    "MariaDB": ("mariadb",),
    "Redis": ("redis",),
    "Apache Cassandra": ("apache cassandra", "cassandra"),
    "Neo4j": ("neo4j",),
}


VENDOR_PLATFORM_TOOL_ALIASES: dict[str, tuple[str, ...]] = {
    "AWS": ("amazon web services", "aws"),
    "Amazon S3": ("amazon s3", "aws s3"),
    "Amazon EC2": ("amazon ec2", "aws ec2"),
    "AWS Lambda": ("aws lambda", "amazon lambda"),
    "AWS Glue": ("aws glue", "amazon glue"),
    "AWS Glue Data Catalog": ("aws glue data catalog", "glue data catalog"),
    "Amazon Athena": ("amazon athena", "aws athena"),
    "Amazon Redshift": ("amazon redshift", "aws redshift", "redshift"),
    "Amazon EMR": ("amazon emr", "aws emr", "emr"),
    "Amazon Kinesis": ("amazon kinesis", "aws kinesis", "kinesis"),
    "Amazon DynamoDB": ("amazon dynamodb", "aws dynamodb", "dynamodb"),
    "Amazon RDS": ("amazon rds", "aws rds"),
    "Amazon Aurora": ("amazon aurora", "aws aurora"),
    "Amazon ECS": ("amazon ecs", "aws ecs"),
    "Amazon EKS": ("amazon eks", "aws eks", "eks"),
    "AWS Fargate": ("aws fargate", "fargate"),
    "Amazon MSK": ("amazon msk", "aws msk", "msk"),
    "Amazon SQS": ("amazon sqs", "aws sqs", "sqs"),
    "Amazon SNS": ("amazon sns", "aws sns", "sns"),
    "AWS Step Functions": ("aws step functions", "step functions"),
    "Amazon EventBridge": ("amazon eventbridge", "aws eventbridge", "eventbridge"),
    "Amazon CloudWatch": ("amazon cloudwatch", "aws cloudwatch", "cloudwatch"),
    "AWS Lake Formation": ("aws lake formation", "lake formation"),
    "Amazon SageMaker": ("amazon sagemaker", "aws sagemaker", "sagemaker"),
    "Amazon Bedrock": ("amazon bedrock", "aws bedrock", "bedrock"),
    "AWS IAM": ("aws iam",),
    "AWS KMS": ("aws kms", "kms"),
    "AWS DMS": ("aws dms", "database migration service"),
    "AWS AppFlow": ("aws appflow", "appflow"),
    "Amazon QuickSight": ("amazon quicksight", "aws quicksight", "quicksight"),
    "Azure": ("microsoft azure", "azure"),
    "Azure Databricks": ("azure databricks",),
    "Azure Synapse Analytics": ("azure synapse analytics", "azure synapse"),
    "Azure Data Factory": ("azure data factory",),
    "Azure Data Lake Storage": ("azure data lake storage", "adls", "adls gen2", "azure data lake"),
    "Azure Event Hubs": ("azure event hubs", "event hubs"),
    "Azure HDInsight": ("azure hdinsight", "hdinsight"),
    "Microsoft Fabric": ("microsoft fabric", "fabric data factory", "fabric synapse"),
    "Azure SQL": ("azure sql", "azure sql database"),
    "Azure Cosmos DB": ("azure cosmos db", "cosmos db"),
    "Microsoft Purview": ("microsoft purview", "purview"),
    "Power BI": ("power bi",),
    "Azure Functions": ("azure functions",),
    "Azure Logic Apps": ("azure logic apps", "logic apps"),
    "Azure DevOps": ("azure devops", "azure pipelines"),
    "Azure Kubernetes Service": ("azure kubernetes service", "aks"),
    "GCP": ("google cloud platform", "google cloud", "gcp"),
    "Google Cloud Storage": ("google cloud storage", "gcs", "cloud storage"),
    "BigQuery": ("bigquery", "google bigquery"),
    "Dataflow": ("google cloud dataflow", "google dataflow", "dataflow"),
    "Dataproc": ("google cloud dataproc", "google dataproc", "dataproc"),
    "Pub/Sub": ("google pub/sub", "google pubsub", "pub/sub", "pubsub"),
    "Bigtable": ("google bigtable", "bigtable"),
    "Spanner": ("google spanner", "spanner"),
    "Cloud Composer": ("cloud composer",),
    "Dataform": ("google dataform", "dataform"),
    "Dataplex": ("google dataplex", "dataplex"),
    "Vertex AI": ("vertex ai",),
    "Cloud Run": ("cloud run",),
    "Google Kubernetes Engine": ("google kubernetes engine", "gke"),
    "Looker": ("looker",),
    "Looker Studio": ("looker studio",),
    "Databricks": ("databricks",),
    "Snowflake": ("snowflake",),
    "Confluent Cloud": ("confluent cloud",),
    "Confluent Platform": ("confluent platform",),
    "MongoDB Atlas": ("mongodb atlas", "atlas database", "atlas cluster"),
    "GitHub": ("github",),
    "GitHub Actions": ("github actions",),
    "GitLab": ("gitlab",),
    "CircleCI": ("circleci", "circle ci"),
    "Bitbucket": ("bitbucket",),
    "Jira": ("jira",),
    "Confluence": ("confluence",),
    "ServiceNow": ("servicenow", "service now"),
    "Okta": ("okta",),
    "PagerDuty": ("pagerduty", "pager duty"),
    "Datadog": ("datadog", "data dog"),
    "New Relic": ("new relic",),
    "Splunk": ("splunk",),
    "Dynatrace": ("dynatrace",),
    "Sumo Logic": ("sumo logic",),
    "Honeycomb": ("honeycomb",),
    "Databricks Unity Catalog": ("unity catalog",),
    "Snowflake Snowpipe": ("snowpipe",),
    "Fivetran": ("fivetran",),
    "Matillion": ("matillion",),
    "Informatica": ("informatica",),
    "Talend": ("talend",),
    "Alteryx": ("alteryx",),
    "Tableau": ("tableau",),
    "Qlik Sense": ("qlik sense",),
    "QlikView": ("qlikview", "qlik view"),
    "ThoughtSpot": ("thoughtspot", "thought spot"),
    "Sigma": ("sigma computing",),
    "MicroStrategy": ("microstrategy", "micro strategy"),
    "Mode": ("mode analytics",),
    "Domo": ("domo",),
    "Sisense": ("sisense",),
    "Collibra": ("collibra",),
    "Alation": ("alation",),
    "Atlan": ("atlan",),
    "Monte Carlo": ("monte carlo", "monte carlo data"),
    "Datafold": ("datafold", "data fold"),
    "Immuta": ("immuta",),
    "BigID": ("bigid", "big id"),
    "Rivery": ("rivery",),
    "Hevo": ("hevo", "hevo data"),
    "Stitch": ("stitch data", "stitch"),
    "Segment": ("segment",),
    "Hightouch": ("hightouch", "high touch"),
    "Census": ("census reverse etl", "census"),
    "Astronomer": ("astronomer",),
    "Starburst": ("starburst", "starburst enterprise"),
    "Denodo": ("denodo",),
    "Oracle Autonomous Database": ("oracle autonomous database"),
    "Teradata": ("teradata",),
    "SAP HANA": ("sap hana",),
    "SAS": ("sas",),
}


def _alias_pattern(alias: str) -> re.Pattern[str]:
    escaped = re.escape(alias.lower())
    return re.compile(rf"(?<![a-z0-9]){escaped}(?![a-z0-9])")


def _compile_bucket(
    aliases_by_canonical: dict[str, tuple[str, ...]]
) -> list[tuple[str, str, re.Pattern[str]]]:
    compiled = []
    for canonical, aliases in aliases_by_canonical.items():
        for alias in sorted(set(aliases), key=len, reverse=True):
            compiled.append((canonical, alias, _alias_pattern(alias)))
    return compiled


OPEN_GENERAL_PATTERNS = _compile_bucket(OPEN_GENERAL_TOOL_ALIASES)
VENDOR_PLATFORM_PATTERNS = _compile_bucket(VENDOR_PLATFORM_TOOL_ALIASES)


def extract_tool_buckets(text: str) -> dict[str, list[str]]:
    """Extract known tools from text into open/general and vendor buckets."""
    lowered = text.lower()
    found: dict[str, dict[str, int]] = {
        "open_general": {},
        "vendor_platform": {},
    }

    for bucket_name, patterns in (
        ("open_general", OPEN_GENERAL_PATTERNS),
        ("vendor_platform", VENDOR_PLATFORM_PATTERNS),
    ):
        for canonical, _alias, pattern in patterns:
            match = pattern.search(lowered)
            if match:
                start = match.start()
                current = found[bucket_name].get(canonical)
                if current is None or start < current:
                    found[bucket_name][canonical] = start

    return {
        bucket_name: [
            canonical
            for canonical, _position in sorted(bucket_matches.items(), key=lambda item: item[1])
        ]
        for bucket_name, bucket_matches in found.items()
    }
